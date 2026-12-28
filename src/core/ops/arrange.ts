// Расстановка строк и столбцов на своём листе: перемешать, чередовать, раздать по листам, найти строку
// по слову и поставить рядом с другой, отбивка пустыми строками, порядок столбцов по образцу и по сумме,
// значения столбцов друг под друга, обмен значений и сдвиг вверх-вниз.
import { z } from 'zod';
import type { RawCellContent } from 'hyperformula';
import { cellKey } from '../address';
import { insertRowsInBulk } from '../bulk-rows';
import { OpError } from '../errors';
import { isDateFormat } from '../format';
import { shiftRelative } from '../formula-refs';
import { t } from '../i18n';
import { remapAxis, type CellMeta } from '../meta';
import { relocate } from '../relocate';
import { freeSheetName } from '../transfer';
import { isEmptyContent, type Workbook } from '../workbook';
import { arrangeRows, checkColumnMerges, checkNoRowMerges, colInsertIndex, whereLabel, zColTarget } from './axis';
import { MAX_ROWS, moveAxisBlocks, permuteColumns, resolveMerges, zColumn, zSheet } from './common';
import { checkRowsTo, matchedRows, moveMatchedRows, sendRows, zCondition } from './condition';
import { MAX_GROUPS, sheetNameFor } from './fill';
import { normKey } from './keys';
import { checkOtherSheet, textMatcher, zCopy, zTo } from './pick';
import { columnsIn, needHeader } from './reshape';
import { defineOp } from './types';

/** Строки данных (с нуля), в которых есть хоть что-то. */
function filledRows(wb: Workbook, sheet: number): number[] {
  const { rows, cols } = wb.size(sheet);
  const out: number[] = [];
  for (let r = wb.hasHeader(sheet) ? 1 : 0; r < rows; r++)
    for (let c = 0; c < cols; c++)
      if (!isEmptyContent(wb.raw(sheet, r, c))) {
        out.push(r);
        break;
      }
  return out;
}

// ───────────────────────── случайный порядок ─────────────────────────

const zSeed = z.number().int().optional().describe(t('schema.seed'));

/**
 * Случайные числа, которые можно повторить: одна и та же книга и та же команда дают один и тот же порядок.
 * Поэтому «Что произойдёт» показывает ровно то, что потом выполнится, а рецепт проверяется тестом.
 */
function dice(wb: Workbook, seed: number | undefined): (n: number) => number {
  let s = (seed ?? wb.order.reduce((n, id) => (n * 31 + wb.size(id).rows) | 0, 7)) >>> 0;
  return (n) => {
    // mulberry32
    s = (s + 0x6d2b79f5) >>> 0;
    let x = Math.imul(s ^ (s >>> 15), 1 | s);
    x = (x + Math.imul(x ^ (x >>> 7), 61 | x)) ^ x;
    return Math.floor((((x ^ (x >>> 14)) >>> 0) / 4294967296) * n);
  };
}

function shuffle(list: number[], roll: (n: number) => number): number[] {
  const out = [...list];
  for (let i = out.length - 1; i > 0; i--) {
    const j = roll(i + 1);
    [out[i], out[j]] = [out[j], out[i]];
  }
  return out;
}

export const mixRows = defineOp({
  name: 'mixRows',
  title: t('op.mixRows.title'),
  description: t('op.mixRows.desc'),
  schema: z.object({ sheet: zSheet, alternateBy: zColumn.optional().describe(t('schema.alternateBy')), seed: zSeed }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    if (p.alternateBy) columnsIn(wb, sheet, [p.alternateBy]);
    checkNoRowMerges(wb, sheet);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const rows = filledRows(wb, sheet);
    if (rows.length < 2) return { description: t('op.reverseRows.nothing'), overwritten: 0, notes: [] };
    if (!p.alternateBy) {
      arrangeRows(wb, sheet, shuffle(rows, dice(wb, p.seed)));
      return { description: t('op.mixRows.random', { count: rows.length }), overwritten: 0, notes: [] };
    }
    const col = wb.resolveColumn(sheet, p.alternateBy);
    const groups = new Map<string, number[]>();
    const rest: number[] = [];
    for (const r of rows) {
      const k = normKey(wb.value(sheet, r, col));
      if (!k) rest.push(r);
      else if (groups.has(k)) groups.get(k)!.push(r);
      else groups.set(k, [r]);
    }
    const lists = [...groups.values()];
    const longest = lists.reduce((n, l) => Math.max(n, l.length), 0);
    const order: number[] = [];
    // По одной строке из каждой группы, пока группы не кончатся; строки без значения — в конец.
    for (let i = 0; i < longest; i++) for (const l of lists) if (i < l.length) order.push(l[i]);
    arrangeRows(wb, sheet, [...order, ...rest]);
    return { description: t('op.mixRows.alternate', { col: wb.colLabel(sheet, col), count: rows.length, groups: lists.length }), overwritten: 0, notes: [] };
  },
});

export const moveRandomRows = defineOp({
  name: 'moveRandomRows',
  title: t('op.moveRandomRows.title'),
  description: t('op.moveRandomRows.desc'),
  schema: z.object({ sheet: zSheet, count: z.number().int().min(1).describe(t('schema.randomCount')), to: zTo, copy: zCopy, seed: zSeed }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    checkRowsTo(wb, sheet, p);
    checkOtherSheet(wb, sheet, p.to);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const rows = filledRows(wb, sheet);
    const list = shuffle(rows, dice(wb, p.seed)).slice(0, p.count).sort((a, b) => a - b);
    const res = moveMatchedRows(wb, sheet, list, p.to, p.copy, t('cond.random', { count: p.count }));
    if (rows.length < p.count) res.notes.push(t('note.randomFew', { n: rows.length }));
    return res;
  },
});

// ───────────────────────── строка рядом с другой, раздел между строками ─────────────────────────

/** Строки данных, где в любой ячейке есть слово. */
function rowsWith(wb: Workbook, sheet: number, text: string): number[] {
  const hit = textMatcher(text, false);
  const { cols } = wb.size(sheet);
  return filledRows(wb, sheet).filter((r) => {
    for (let c = 0; c < cols; c++) {
      const v = wb.value(sheet, r, c);
      if (v !== null && v !== undefined && typeof v !== 'object' && v !== '' && hit(String(v))) return true;
    }
    return false;
  });
}

const zText = z.string().trim().min(1);

export const moveRowsNear = defineOp({
  name: 'moveRowsNear',
  title: t('op.moveRowsNear.title'),
  description: t('op.moveRowsNear.desc'),
  schema: z.object({
    sheet: zSheet,
    text: zText.describe(t('schema.nearText')),
    near: zText.describe(t('schema.nearAnchor')),
    place: z.enum(['before', 'after']).default('after').describe(t('schema.nearPlace')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const found = rowsWith(wb, sheet, p.text);
    if (!found.length) throw new OpError('textNotFound', { text: p.text });
    if (!rowsWith(wb, sheet, p.near).some((r) => !found.includes(r))) throw new OpError('textNotFound', { text: p.near });
  },
  apply(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const found = new Set(rowsWith(wb, sheet, p.text));
    const anchors = rowsWith(wb, sheet, p.near).filter((r) => !found.has(r));
    const notes: string[] = [];
    const count = found.size;
    resolveMerges(wb, sheet, 'row', found, ctx.mergePolicy, notes);
    moveAxisBlocks(wb, sheet, 'row', [...found].sort((a, b) => a - b), p.place === 'before' ? anchors[0] : anchors[0] + 1);
    if (anchors.length > 1) notes.push(t('note.nearMany', { text: p.near, n: anchors.length }));
    return { description: t(p.place === 'before' ? 'op.moveRowsNear.before' : 'op.moveRowsNear.after', { text: p.text, near: p.near, count }), overwritten: 0, notes };
  },
});

/** Раздел таблицы: от первой строки со словом from до следующей строки со словом until включительно. */
function section(wb: Workbook, sheet: number, from: string, until: string | undefined): number[] {
  const start = rowsWith(wb, sheet, from)[0];
  if (start === undefined) throw new OpError('textNotFound', { text: from });
  let end = wb.size(sheet).rows - 1;
  if (until !== undefined) {
    const e = rowsWith(wb, sheet, until).find((r) => r > start);
    if (e === undefined) throw new OpError('textNotBelow', { text: until, from });
    end = e;
  }
  return Array.from({ length: end - start + 1 }, (_, i) => start + i);
}

export const moveRowsBetween = defineOp({
  name: 'moveRowsBetween',
  title: t('op.moveRowsBetween.title'),
  description: t('op.moveRowsBetween.desc'),
  schema: z.object({
    sheet: zSheet,
    from: zText.describe(t('schema.sectionFrom')),
    until: zText.optional().describe(t('schema.sectionUntil')),
    to: zTo,
    copy: zCopy,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    checkRowsTo(wb, sheet, p);
    checkOtherSheet(wb, sheet, p.to);
    section(wb, sheet, p.from, p.until);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const cond = t(p.until === undefined ? 'cond.sectionToEnd' : 'cond.section', { from: p.from, until: p.until ?? '' });
    return moveMatchedRows(wb, sheet, section(wb, sheet, p.from, p.until), p.to, p.copy, cond);
  },
});

// ───────────────────────── раздать строки поровну ─────────────────────────

export const dealRows = defineOp({
  name: 'dealRows',
  title: t('op.dealRows.title'),
  description: t('op.dealRows.desc'),
  schema: z.object({
    sheet: zSheet,
    parts: z.number().int().min(2).max(MAX_GROUPS).optional().describe(t('schema.dealParts')),
    names: z.array(z.string().trim().min(1)).min(2).max(MAX_GROUPS).optional().describe(t('schema.dealNames')),
    by: z.enum(['turn', 'block']).default('turn').describe(t('schema.dealBy')),
    copy: zCopy,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    if (!p.parts && !p.names) throw new OpError('dealHow');
    if (filledRows(wb, sheet).length < 2) throw new OpError('noRows');
    const own = wb.sheetName(sheet).toLowerCase();
    const names = p.names?.map((n) => sheetNameFor('', n).toLowerCase()) ?? [];
    if (names.includes(own)) throw new OpError('keySameSheet');
    if (new Set(names).size !== names.length) throw new OpError('dealSameNames');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const rows = filledRows(wb, sheet);
    const n = Math.min(p.names?.length ?? p.parts!, rows.length);
    const lists = Array.from({ length: n }, (): number[] => []);
    // Кусками: первые листы получают на строку больше, если поровну не делится.
    const size = Math.floor(rows.length / n);
    const extra = rows.length % n;
    let at = 0;
    if (p.by === 'block') lists.forEach((l, i) => l.push(...rows.slice(at, (at += size + (i < extra ? 1 : 0)))));
    else rows.forEach((r, i) => lists[i % n].push(r));
    const { names } = sendRows(
      wb,
      sheet,
      // Свои имена — листы, которые выбрал пользователь; придуманные программой не должны попасть в чужой лист.
      lists.map((l, i) => ({ rows: l, sheet: p.names ? sheetNameFor('', p.names[i]) : freeSheetName(wb, t('op.dealRows.sheet', { n: i + 1 })) })),
      p.copy,
    );
    return {
      description: t(p.copy ? 'op.dealRows.copied' : 'op.dealRows.done', { count: rows.length, sheets: names.map((x) => `«${x}»`).join(', ') }),
      overwritten: 0,
      notes: [],
    };
  },
});

// ───────────────────────── пустые строки между группами ─────────────────────────

/** Больше вставок — это уже не оформление таблицы, а ошибка в команде. */
const MAX_GAPS = 100_000;
/** Несколько вставок библиотека делает быстро сама. */
const FEW_GAPS = 16;

export const spaceRows = defineOp({
  name: 'spaceRows',
  title: t('op.spaceRows.title'),
  description: t('op.spaceRows.desc'),
  schema: z.object({
    sheet: zSheet,
    column: zColumn.optional().describe(t('schema.spaceColumn')),
    every: z.number().int().min(1).optional().describe(t('schema.spaceEvery')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    if (p.column) columnsIn(wb, sheet, [p.column]);
    if (!p.column === !p.every) throw new OpError('spaceHow');
    checkNoRowMerges(wb, sheet);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const rows = filledRows(wb, sheet);
    const col = p.column ? wb.resolveColumn(sheet, p.column) : -1;
    // Перед какими строками (номера до вставки) появится пустая.
    const gaps: number[] = [];
    for (let i = 1; i < rows.length; i++) {
      if (rows[i] !== rows[i - 1] + 1) continue; // пустая строка здесь уже есть
      if (p.every ? i % p.every === 0 : normKey(wb.value(sheet, rows[i], col)) !== normKey(wb.value(sheet, rows[i - 1], col))) gaps.push(rows[i]);
    }
    if (!gaps.length) return { description: t('op.spaceRows.none'), overwritten: 0, notes: [] };
    const total = wb.size(sheet).rows + gaps.length;
    if (gaps.length > MAX_GAPS || total > MAX_ROWS) throw new OpError('tooManyGaps', { n: gaps.length, max: MAX_GAPS });
    // shift[r] — сколько пустых строк появится выше строки r; ниже последней вставки число уже не меняется.
    const shift = new Int32Array(gaps.at(-1)! + 1);
    for (const g of gaps) shift[g]++;
    for (let i = 1; i < shift.length; i++) shift[i] += shift[i - 1];
    const place = (r: number) => r + (r < shift.length ? shift[r] : gaps.length);
    if (gaps.length <= FEW_GAPS || !insertRowsInBulk(wb, sheet, gaps, place))
      wb.mutate(() => {
        // Снизу вверх: номера верхних строк при вставке не сдвигаются.
        for (let i = gaps.length - 1; i >= 0; i--) wb.hf.addRows(sheet, [gaps[i], 1]);
      });
    const m = wb.metaW(sheet);
    const span = <T extends { r1: number; r2: number }>(r: T): T => ({ ...r, r1: place(r.r1), r2: place(r.r2) });
    // Правила и фильтр растягиваются на вставленные строки, как в Excel.
    const rules = { validations: m.validations.map((x) => ({ ...x, rect: span(x.rect) })), condFormats: m.condFormats.map((x) => ({ ...x, rect: span(x.rect) })) };
    const filter = m.autoFilter && span(m.autoFilter);
    remapAxis(m, 'row', place);
    Object.assign(m, rules);
    if (filter) m.autoFilter = filter;
    return {
      description: p.every ? t('op.spaceRows.every', { every: p.every, count: gaps.length }) : t('op.spaceRows.done', { col: wb.colLabel(sheet, col), count: gaps.length }),
      overwritten: 0,
      notes: [],
    };
  },
});

// ───────────────────────── порядок столбцов ─────────────────────────

export const orderColumnsLike = defineOp({
  name: 'orderColumnsLike',
  title: t('op.orderColumnsLike.title'),
  description: t('op.orderColumnsLike.desc'),
  schema: z.object({ sheet: zSheet, like: z.string().min(1).describe(t('schema.columnsLike')) }),
  check(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const like = wb.sheetId(p.like);
    if (sheet === like) throw new OpError('keySameSheet');
    needHeader(wb, sheet);
    needHeader(wb, like);
    checkColumnMerges(wb, sheet, likeOrder(wb, sheet, like).want, ctx);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const like = wb.sheetId(p.like);
    const { want, found, missing } = likeOrder(wb, sheet, like);
    const names = { sheet: wb.sheetName(like) };
    if (!found) return { description: t('op.orderColumnsLike.none', names), overwritten: 0, notes: [] };
    permuteColumns(wb, sheet, want);
    const notes = missing.length ? [t('note.columnsAbsent', { cols: missing.map((h) => `«${h}»`).join(', ') })] : [];
    return { description: t('op.orderColumnsLike.done', { ...names, count: found }), overwritten: 0, notes };
  },
});

/** Столбцы в порядке заголовков образца; своих столбцов, которых в образце нет, порядок прежний — в конце. */
function likeOrder(wb: Workbook, sheet: number, like: number): { want: number[]; found: number; missing: string[] } {
  const own = wb.headers(sheet).map(normKey);
  const used = new Set<number>();
  const missing: string[] = [];
  for (const h of wb.headers(like)) {
    if (!h) continue;
    // Второй столбец с тем же названием берёт второе место, а не первое.
    const i = own.findIndex((x, k) => x === normKey(h) && !used.has(k));
    if (i >= 0) used.add(i);
    else missing.push(h);
  }
  return { want: [...used, ...own.map((_, i) => i).filter((i) => !used.has(i))], found: used.size, missing };
}

/** Столбцы, где под заголовком только числа (не даты), и их суммы. */
function numberColumns(wb: Workbook, sheet: number, list: number[]): Map<number, number> {
  const { rows } = wb.size(sheet);
  const cells = wb.meta.get(sheet)!.cells;
  const out = new Map<number, number>();
  for (const c of list) {
    let sum = 0;
    let n = 0;
    let ok = true;
    for (let r = wb.hasHeader(sheet) ? 1 : 0; r < rows && ok; r++) {
      const v = wb.value(sheet, r, c);
      if (isEmptyContent(v)) continue;
      const fmt = cells.get(cellKey(r, c))?.style?.numFmt;
      ok = typeof v === 'number' && !isDateFormat(typeof fmt === 'string' ? fmt : undefined);
      if (ok) sum += v as number;
      n++;
    }
    if (ok && n) out.set(c, sum);
  }
  return out;
}

function totalsOrder(wb: Workbook, sheet: number, refs: string[] | undefined, descending: boolean): { want: number[]; sorted: number[] } {
  const { cols } = wb.size(sheet);
  const all = Array.from({ length: cols }, (_, c) => c);
  const totals = numberColumns(wb, sheet, refs?.length ? columnsIn(wb, sheet, refs) : all);
  const slots = [...totals.keys()].sort((a, b) => a - b);
  const sorted = [...slots].sort((a, b) => (descending ? -1 : 1) * (totals.get(a)! - totals.get(b)!) || a - b);
  // Числовые столбцы меняются местами между собой; название товара и прочие остаются там, где стояли.
  slots.forEach((slot, i) => (all[slot] = sorted[i]));
  return { want: all, sorted };
}

export const sortColumnsByTotal = defineOp({
  name: 'sortColumnsByTotal',
  title: t('op.sortColumnsByTotal.title'),
  description: t('op.sortColumnsByTotal.desc'),
  schema: z.object({
    sheet: zSheet,
    columns: z.array(zColumn).min(2).optional().describe(t('schema.totalColumns')),
    descending: z.boolean().default(true).describe(t('schema.totalDescending')),
  }),
  check(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const { want, sorted } = totalsOrder(wb, sheet, p.columns, p.descending);
    if (sorted.length < 2) throw new OpError('fewNumberColumns');
    checkColumnMerges(wb, sheet, want, ctx);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const { want, sorted } = totalsOrder(wb, sheet, p.columns, p.descending);
    const cols = sorted.map((c) => wb.colLabel(sheet, c)).join(', ');
    permuteColumns(wb, sheet, want);
    return { description: t(p.descending ? 'op.sortColumnsByTotal.done' : 'op.sortColumnsByTotal.doneUp', { cols }), overwritten: 0, notes: [] };
  },
});

export const moveColumnsByText = defineOp({
  name: 'moveColumnsByText',
  title: t('op.moveColumnsByText.title'),
  description: t('op.moveColumnsByText.desc'),
  schema: z.object({ sheet: zSheet, text: zText.describe(t('schema.headerText')), target: zColTarget }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    needHeader(wb, sheet);
    colInsertIndex(wb, sheet, p.target);
  },
  apply(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const hit = textMatcher(p.text, false);
    const sel = new Set(wb.headers(sheet).flatMap((h, i) => (h && hit(h) ? [i] : [])));
    if (!sel.size) return { description: t('op.moveColumnsByText.none', { text: p.text }), overwritten: 0, notes: [] };
    const notes: string[] = [];
    const cols = [...sel].map((c) => wb.colLabel(sheet, c)).join(', ');
    const where = whereLabel(p.target, (x) => wb.colLabel(sheet, wb.resolveColumn(sheet, x)));
    const at = colInsertIndex(wb, sheet, p.target);
    resolveMerges(wb, sheet, 'col', sel, ctx.mergePolicy, notes);
    moveAxisBlocks(wb, sheet, 'col', [...sel].sort((a, b) => a - b), at);
    return { description: t('op.moveColumnsByText.done', { cols, where }), overwritten: 0, notes };
  },
});

// ───────────────────────── значения столбцов ─────────────────────────

export const stackColumns = defineOp({
  name: 'stackColumns',
  title: t('op.stackColumns.title'),
  description: t('op.stackColumns.desc'),
  schema: z.object({ sheet: zSheet, columns: z.array(zColumn).min(1).describe(t('schema.stackColumns')), under: zColumn.describe(t('schema.stackUnder')) }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const [under] = columnsIn(wb, sheet, [p.under]);
    if (columnsIn(wb, sheet, p.columns).includes(under)) throw new OpError('sameColumn');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const [under] = columnsIn(wb, sheet, [p.under]);
    const list = columnsIn(wb, sheet, p.columns);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const filled = (r: number, c: number) => !isEmptyContent(wb.raw(sheet, r, c));
    let next = rows;
    while (next > first && !filled(next - 1, under)) next--;
    const at = new Map<string, number>();
    const sources: { sheet: number; rect: { r1: number; c1: number; r2: number; c2: number } }[] = [];
    for (const c of list)
      for (let r = first; r < rows; r++)
        if (filled(r, c)) {
          at.set(cellKey(r, c), next++);
          sources.push({ sheet, rect: { r1: r, c1: c, r2: r, c2: c } });
        }
    const names = { cols: list.map((c) => wb.colLabel(sheet, c)).join(', '), under: wb.colLabel(sheet, under) };
    if (!sources.length) return { description: t('op.stackColumns.none', names), overwritten: 0, notes: [] };
    if (next > MAX_ROWS) throw new OpError('resultTooBig', { rows: next, cols: 1 });
    // Место вставки начинается под последним значением столбца, поэтому затирать нечего.
    relocate(wb, { sources, map: (x) => ({ sheet, row: at.get(cellKey(x.row, x.col))!, col: under }) });
    return { description: t('op.stackColumns.done', { ...names, count: sources.length }), overwritten: 0, notes: [] };
  },
});

/**
 * Меняет содержимое ячеек, а ссылки формул не трогает: значения стояли не на своих местах, и формула «=B2*C2»
 * после исправления обязана считать те же ячейки, что и раньше. Формат числа и гиперссылка едут за значением, иначе дата стала бы числом.
 */
function writeCells(wb: Workbook, sheet: number, cells: { row: number; col: number; v: RawCellContent; from?: Carried }[]): void {
  wb.mutate(() => {
    for (const c of cells) wb.hf.setCellContents({ sheet, row: c.row, col: c.col }, c.v);
  });
  const m = wb.metaW(sheet);
  for (const c of cells) {
    const k = cellKey(c.row, c.col);
    const own: CellMeta = m.cells.get(k) ?? {};
    // У опустевшей ячейки формат остаётся своим, а гиперссылка уходит вместе с текстом.
    const fmt = isEmptyContent(c.v) ? own.style?.numFmt : c.from?.numFmt;
    if (own.style?.numFmt === fmt && own.link === c.from?.link) continue;
    const next: CellMeta = { ...own, style: { ...own.style, numFmt: fmt }, link: c.from?.link };
    if (fmt === undefined) delete next.style!.numFmt;
    if (next.link === undefined) delete next.link;
    m.cells.set(k, next);
  }
}

/** То, что едет вместе со значением: формат числа и гиперссылка. */
type Carried = { numFmt: unknown; link: CellMeta['link'] };
const carried = (wb: Workbook, sheet: number, row: number, col: number): Carried => {
  const m = wb.meta.get(sheet)!.cells.get(cellKey(row, col));
  return { numFmt: m?.style?.numFmt, link: m?.link };
};

export const swapValues = defineOp({
  name: 'swapValues',
  title: t('op.swapValues.title'),
  description: t('op.swapValues.desc'),
  schema: z.object({
    sheet: zSheet,
    a: zColumn.describe(t('schema.swapA')),
    b: zColumn.describe(t('schema.swapB')),
    conditions: z.array(zCondition).optional().describe(t('schema.valuesWhere')),
    join: z.enum(['and', 'or']).default('and').describe(t('schema.join')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    if (columnsIn(wb, sheet, [p.a, p.b]).length < 2) throw new OpError('sameColumn');
    for (const c of p.conditions ?? []) wb.resolveColumn(sheet, c.column);
    checkNoRowMerges(wb, sheet);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const [a, b] = columnsIn(wb, sheet, [p.a, p.b]);
    const rows = (p.conditions?.length ? matchedRows(wb, sheet, p.conditions, p.join) : filledRows(wb, sheet)).filter((r) => wb.raw(sheet, r, a) !== wb.raw(sheet, r, b));
    const names = { a: wb.colLabel(sheet, a), b: wb.colLabel(sheet, b) };
    if (!rows.length) return { description: t('op.swapValues.none', names), overwritten: 0, notes: [] };
    writeCells(
      wb,
      sheet,
      rows.flatMap((row) => [
        { row, col: a, v: wb.raw(sheet, row, b), from: carried(wb, sheet, row, b) },
        { row, col: b, v: wb.raw(sheet, row, a), from: carried(wb, sheet, row, a) },
      ]),
    );
    return { description: t('op.swapValues.done', { ...names, count: rows.length }), overwritten: 0, notes: [] };
  },
});

export const shiftValues = defineOp({
  name: 'shiftValues',
  title: t('op.shiftValues.title'),
  description: t('op.shiftValues.desc'),
  schema: z.object({
    sheet: zSheet,
    columns: z.array(zColumn).min(1).describe(t('schema.shiftColumns')),
    by: z.number().int().refine((n) => n !== 0).describe(t('schema.shiftBy')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    if (rows + p.by > MAX_ROWS) throw new OpError('resultTooBig', { rows: rows + p.by, cols: 1 });
    checkNoRowMerges(wb, sheet);
    // Вверх двигаем, только если сверху пусто: иначе первые значения пропали бы.
    for (const c of columnsIn(wb, sheet, p.columns))
      for (let r = first; r < Math.min(first - p.by, rows); r++)
        if (!isEmptyContent(wb.raw(sheet, r, c))) throw new OpError('shiftBusy', { col: wb.colLabel(sheet, c), n: -p.by, row: r + 1 });
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const list = columnsIn(wb, sheet, p.columns);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const cells: Parameters<typeof writeCells>[2] = [];
    for (const col of list)
      for (let row = first; row < Math.max(rows, rows + p.by); row++) {
        const from = row - p.by;
        const v = from >= first && from < rows ? wb.raw(sheet, from, col) : null;
        // Формула строки остаётся формулой своей строки: «=B2*2», сдвинутая вниз, считает B3.
        cells.push({ row, col, v: typeof v === 'string' && v.startsWith('=') ? shiftRelative(v, p.by, 0) : v, from: from >= first && from < rows ? carried(wb, sheet, from, col) : undefined });
      }
    writeCells(wb, sheet, cells);
    const cols = list.map((c) => wb.colLabel(sheet, c)).join(', ');
    return { description: t(p.by > 0 ? 'op.shiftValues.down' : 'op.shiftValues.up', { cols, n: Math.abs(p.by) }), overwritten: 0, notes: [] };
  },
});
