// Операции над целыми строками и столбцами.
import { z } from 'zod';
import { colToLetters } from '../address';
import { OpError } from '../errors';
import { t } from '../i18n';
import { remapAxis } from '../meta';
import { isEmptyContent, type Workbook } from '../workbook';
import { moveAxisBlocks, permuteColumns, resolveMerges, rowsLabel, zColumn, zSheet } from './common';
import { defineOp, type OpContext } from './types';

export const zColTarget = z
  .union([
    z.object({ before: zColumn }),
    z.object({ after: zColumn }),
    z.enum(['start', 'end']),
  ])
  .describe(t('schema.colTarget'));

export const zRowSpec = z.union([
  z.number().int().min(1).describe(t('schema.rowNumber')),
  z.object({ from: z.number().int().min(1), to: z.number().int().min(1) }).describe(t('schema.rowSpan')),
]);

const zRowTarget = z
  .union([
    z.object({ before: z.number().int().min(1) }),
    z.object({ after: z.number().int().min(1) }),
    z.enum(['start', 'end']),
  ])
  .describe(t('schema.rowTarget'));

export function whereLabel(target: 'start' | 'end' | { before: string } | { after: string }, label: (x: string) => string): string {
  if (target === 'start') return t('where.start');
  if (target === 'end') return t('where.end');
  if ('before' in target) return t('where.before', { target: label(target.before) });
  return t('where.after', { target: label(target.after) });
}

function columnsOf(wb: Workbook, sheet: number, refs: string[]): number[] {
  if (refs.length === 0) throw new OpError('noColumns');
  const { cols } = wb.size(sheet);
  const idx = refs.map((r) => wb.resolveColumn(sheet, r));
  for (const i of idx) if (i >= cols) throw new OpError('columnNotFound', { name: colToLetters(i) });
  return [...new Set(idx)].sort((a, b) => a - b);
}

// ───────────────────────── moveColumns ─────────────────────────

const moveColumnsSchema = z.object({
  sheet: zSheet,
  columns: z.array(zColumn).min(1).describe(t('schema.columns')),
  target: zColTarget,
});

export function colInsertIndex(wb: Workbook, sheet: number, target: z.infer<typeof zColTarget>): number {
  if (target === 'start') return 0;
  if (target === 'end') return wb.size(sheet).cols;
  if ('before' in target) return wb.resolveColumn(sheet, target.before);
  return wb.resolveColumn(sheet, target.after) + 1;
}

export const moveColumns = defineOp({
  name: 'moveColumns',
  title: t('op.moveColumns.title'),
  description: t('op.moveColumns.desc'),
  schema: moveColumnsSchema,
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const cols = columnsOf(wb, sheet, p.columns);
    if (typeof p.target === 'object') {
      const anchor = wb.resolveColumn(sheet, 'before' in p.target ? p.target.before : p.target.after);
      if (cols.includes(anchor) && cols.length === 1) throw new OpError('targetInsideSelection');
    }
  },
  apply(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const notes: string[] = [];
    const sel = new Set(columnsOf(wb, sheet, p.columns));
    const names = [...sel].map((c) => wb.colLabel(sheet, c));
    const where = whereLabel(p.target, (x) => wb.colLabel(sheet, wb.resolveColumn(sheet, x)));
    const insertBefore = colInsertIndex(wb, sheet, p.target);
    resolveMerges(wb, sheet, 'col', sel, ctx.mergePolicy, notes);
    moveAxisBlocks(wb, sheet, 'col', [...sel].sort((a, b) => a - b), insertBefore);
    const key = names.length === 1 ? 'op.moveColumns.done1' : 'op.moveColumns.doneN';
    return { description: t(key, { cols: names.join(', '), where }), overwritten: 0, notes };
  },
});

// ───────────────────────── moveRows ─────────────────────────

const moveRowsSchema = z.object({
  sheet: zSheet,
  rows: z.array(zRowSpec).min(1).describe(t('schema.rows')),
  target: zRowTarget,
});

export function expandRows(specs: z.infer<typeof zRowSpec>[]): number[] {
  const out = new Set<number>();
  for (const s of specs) {
    if (typeof s === 'number') out.add(s - 1);
    else for (let i = Math.min(s.from, s.to); i <= Math.max(s.from, s.to); i++) out.add(i - 1);
  }
  return [...out].sort((a, b) => a - b);
}

export const moveRows = defineOp({
  name: 'moveRows',
  title: t('op.moveRows.title'),
  description: t('op.moveRows.desc'),
  schema: moveRowsSchema,
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const rows = expandRows(p.rows);
    if (rows.length === 0) throw new OpError('noRows');
    const { rows: n } = wb.size(sheet);
    for (const r of rows) if (r >= n) throw new OpError('rowOutOfRange', { row: r + 1, sheet: wb.sheetName(sheet) });
  },
  apply(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const notes: string[] = [];
    const sel = new Set(expandRows(p.rows));
    const label = rowsLabel([...sel]);
    let insertBefore: number;
    let where: string;
    if (p.target === 'start') {
      insertBefore = wb.hasHeader(sheet) ? 1 : 0;
      where = t('where.start');
    } else if (p.target === 'end') {
      insertBefore = wb.size(sheet).rows;
      where = t('where.end');
    } else if ('before' in p.target) {
      insertBefore = p.target.before - 1;
      where = t('where.before', { target: String(p.target.before) });
    } else {
      insertBefore = p.target.after;
      where = t('where.after', { target: String(p.target.after) });
    }
    resolveMerges(wb, sheet, 'row', sel, ctx.mergePolicy, notes);
    moveAxisBlocks(wb, sheet, 'row', [...sel].sort((a, b) => a - b), insertBefore);
    const key = sel.size === 1 ? 'op.moveRows.done1' : 'op.moveRows.doneN';
    return { description: t(key, { rows: label, where }), overwritten: 0, notes };
  },
});

// ───────────────────────── reorderColumns ─────────────────────────

const reorderSchema = z.object({
  sheet: zSheet,
  order: z
    .array(zColumn)
    .optional()
    .describe(t('schema.order')),
  preset: z.enum(['alphabetical', 'reverse']).optional().describe(t('schema.preset')),
});

function reorderWant(wb: Workbook, sheet: number, p: z.infer<typeof reorderSchema>): number[] {
  const { cols } = wb.size(sheet);
  const want = Array.from({ length: cols }, (_, i) => i);
  if (p.preset === 'reverse') return want.reverse();
  if (p.preset === 'alphabetical') {
    const h = wb.headers(sheet);
    return want.sort((a, b) => (h[a] || colToLetters(a)).localeCompare(h[b] || colToLetters(b), 'ru'));
  }
  const idx = (p.order ?? []).map((r) => wb.resolveColumn(sheet, r));
  if (idx.length === 0) throw new OpError('noColumns');
  const slots = [...new Set(idx)].sort((a, b) => a - b);
  slots.forEach((slot, k) => (want[slot] = idx[k]));
  return want;
}

/** Новый порядок столбцов невозможен, если он разрывает объединённую ячейку. want[место] = прежний номер. */
export function checkColumnMerges(wb: Workbook, sheet: number, want: number[], ctx: OpContext): void {
  const moved = new Set(want.filter((orig, pos) => orig !== pos));
  for (const r of wb.meta.get(sheet)!.merges) {
    if (r.c1 === r.c2) continue;
    for (let c = r.c1; c <= r.c2; c++) {
      if (moved.has(c)) {
        if (ctx.mergePolicy === 'ask') resolveMerges(wb, sheet, 'col', new Set([c]), 'ask', []);
        throw new OpError('mergeBlocksReorder', { range: `${colToLetters(r.c1)}${r.r1 + 1}:${colToLetters(r.c2)}${r.r2 + 1}` });
      }
    }
  }
}

export const reorderColumns = defineOp({
  name: 'reorderColumns',
  title: t('op.reorderColumns.title'),
  description: t('op.reorderColumns.desc'),
  schema: reorderSchema,
  check(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    checkColumnMerges(wb, sheet, reorderWant(wb, sheet, p), ctx);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const want = reorderWant(wb, sheet, p);
    const order =
      p.preset === 'alphabetical'
        ? t('op.reorderColumns.alphabetical')
        : p.preset === 'reverse'
          ? t('op.reorderColumns.reverse')
          : want.filter((o, pos) => o !== pos).map((c) => wb.colLabel(sheet, c)).join(', ');
    permuteColumns(wb, sheet, want);
    return { description: t('op.reorderColumns.done', { order }), overwritten: 0, notes: [] };
  },
});

// ───────────────────────── sortRows ─────────────────────────

const sortSchema = z.object({
  sheet: zSheet,
  keys: z
    .array(
      z.object({
        column: zColumn,
        descending: z.boolean().optional().describe(t('schema.descending')),
        customOrder: z.array(z.string()).optional().describe(t('schema.customOrder')),
        as: z.enum(['length', 'calendar']).optional().describe(t('schema.sortAs')),
      }),
    )
    .min(1),
});

type Cell = ReturnType<Workbook['value']>;

/** Порядок типов как в Excel: числа, текст, логические, ошибки; пустые всегда в конце. */
function typeRank(v: Cell): number {
  if (isEmptyContent(v)) return 9;
  if (typeof v === 'number') return 0;
  if (typeof v === 'string') return 1;
  if (typeof v === 'boolean') return 2;
  return 3;
}

// i18n-ok: названия месяцев и дней недели в таблицах пользователей, по-русски и по-украински
const MONTHS = ['янв|січ', 'фев|лют', 'мар|бер', 'апр|кві', 'ма[йя]|тра', 'июн|чер', 'июл|лип', 'авг|сер', 'сен|вер', 'окт|жов', 'ноя|лис', 'дек|гру'].map((x) => new RegExp(`^(?:${x})`)); // i18n-ok
const DAYS = ['пн|пон', 'вт', 'ср|сер', 'чт|чет', 'пт|пят|п.ят', 'сб|суб', 'вс|вос|нд|нед'].map((x) => new RegExp(`^(?:${x})`)); // i18n-ok

/** Место месяца или дня недели в календаре; чужой текст — после всех. */
export function calendarPlace(text: string): number {
  const s = text.trim().toLowerCase();
  const day = DAYS.findIndex((d) => d.test(s));
  // «Сер» — и «середа», и «серпень»: день недели узнаём только по полному началу.
  if (day >= 0 && !/^(?:сер[пз]?|вер)/.test(s)) return day; // i18n-ok
  if (/^серед/.test(s)) return 2; // i18n-ok
  const month = MONTHS.findIndex((x) => x.test(s));
  const year = /(\d{4})/.exec(s);
  return month < 0 ? Number.MAX_SAFE_INTEGER : month + (year ? +year[1] * 12 : 0);
}

function sortValue(v: Cell, as?: 'length' | 'calendar'): Cell {
  if (!as || isEmptyContent(v)) return v;
  if (as === 'length') return String(v).trim().length;
  return typeof v === 'number' ? v : calendarPlace(String(v));
}

/**
 * Ставит строки данных в новом порядке: order — прежние номера строк (с нуля), сверху вниз.
 * Строки, которых в списке нет, уходят под него. Ссылки на ячейки при этом не следуют
 * за значениями, а оформление переезжает вместе со строками — как при сортировке в Excel.
 */
export function arrangeRows(wb: Workbook, sheet: number, order: number[]): void {
  const { rows } = wb.size(sheet);
  const first = wb.hasHeader(sheet) ? 1 : 0;
  const newPos = Array.from({ length: rows }, (_, i) => i);
  const listed = new Set(order);
  let pos = first;
  for (const r of order) newPos[r] = pos++;
  if (listed.size < rows - first) for (let r = first; r < rows; r++) if (!listed.has(r)) newPos[r] = pos++;
  wb.reorderRows(sheet, newPos);
  remapAxis(wb.metaW(sheet), 'row', (i) => (i < newPos.length ? newPos[i] : i));
}

/** Перестановка строк целиком невозможна, если в данных есть объединение на несколько строк. */
export function checkNoRowMerges(wb: Workbook, sheet: number): void {
  const first = wb.hasHeader(sheet) ? 1 : 0;
  const bad = wb.meta.get(sheet)!.merges.find((r) => r.r2 >= first && r.r1 !== r.r2);
  if (bad) throw new OpError('mergeInRange', { range: `${colToLetters(bad.c1)}${bad.r1 + 1}:${colToLetters(bad.c2)}${bad.r2 + 1}` });
}

export const sortRows = defineOp({
  name: 'sortRows',
  title: t('op.sortRows.title'),
  description: t('op.sortRows.desc'),
  schema: sortSchema,
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    for (const k of p.keys) wb.resolveColumn(sheet, k.column);
    checkNoRowMerges(wb, sheet);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const { rows } = wb.size(sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const keys = p.keys.map((k) => ({
      col: wb.resolveColumn(sheet, k.column),
      dir: k.descending ? -1 : 1,
      as: k.as,
      custom: k.customOrder ? new Map(k.customOrder.map((v, i) => [v.trim().toLowerCase(), i])) : undefined,
    }));
    const data = Array.from({ length: rows - first }, (_, i) => first + i);
    const vals = keys.map((k) => data.map((r) => sortValue(wb.value(sheet, r, k.col), k.as)));
    const order = data.map((_, i) => i);
    order.sort((a, b) => {
      for (let ki = 0; ki < keys.length; ki++) {
        const k = keys[ki];
        const va = vals[ki][a];
        const vb = vals[ki][b];
        const ea = isEmptyContent(va);
        const eb = isEmptyContent(vb);
        if (ea || eb) {
          if (ea !== eb) return ea ? 1 : -1; // пустые в конце при любом направлении
          continue;
        }
        let d: number;
        if (k.custom) {
          const ia = k.custom.get(String(va).trim().toLowerCase()) ?? Infinity;
          const ib = k.custom.get(String(vb).trim().toLowerCase()) ?? Infinity;
          d = ia === ib ? 0 : ia < ib ? -1 : 1;
        } else {
          d = typeRank(va) - typeRank(vb);
          if (d === 0) {
            if (typeof va === 'number' && typeof vb === 'number') d = va - vb;
            else d = String(va).localeCompare(String(vb), 'ru', { sensitivity: 'base', numeric: true });
          }
        }
        if (d !== 0) return d * k.dir;
      }
      return a - b; // устойчивая сортировка
    });
    arrangeRows(wb, sheet, order.map((i) => first + i));
    const label = p.keys
      .map((k) => wb.colLabel(sheet, wb.resolveColumn(sheet, k.column)) + (k.descending ? t('op.sortRows.desc_suffix') : ''))
      .join(', ');
    return { description: t('op.sortRows.done', { keys: label }), overwritten: 0, notes: [] };
  },
});


// ───────────────────────── reverseRows ─────────────────────────

/** Строки таблицы в обратном порядке (последняя становится первой). Заголовок остаётся на месте. */
export const reverseRows = defineOp({
  name: 'reverseRows',
  title: t('op.reverseRows.title'),
  description: t('op.reverseRows.desc'),
  schema: z.object({ sheet: zSheet }),
  check(wb, p) {
    checkNoRowMerges(wb, wb.sheetId(p.sheet));
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const count = Math.max(rows - first, 0);
    if (count < 2) return { description: t('op.reverseRows.nothing'), overwritten: 0, notes: [] };
    arrangeRows(wb, sheet, Array.from({ length: count }, (_, i) => rows - 1 - i));
    return { description: t('op.reverseRows.done', { count }), overwritten: 0, notes: [] };
  },
});
