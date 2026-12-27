// Отбор строк и столбцов «на глаз»: каждая N-я строка, самые большие и самые маленькие значения,
// строки со словом, столбцы на другой лист, пустые столбцы.
// Сами строки уезжают тем же способом, что и «Переместить по условию».
import { z } from 'zod';
import { OpError } from '../errors';
import { t } from '../i18n';
import { relocate } from '../relocate';
import { buildClip, pasteClip } from '../transfer';
import { norm, stem } from '../words';
import { isEmptyContent, type Workbook } from '../workbook';
import { moveAxisBlocks, removeAxisItems, resolveMerges, zColumn, zSheet } from './common';
import { asNumber, moveMatchedRows } from './condition';
import { defineOp } from './types';

const zTo = z
  .union([z.object({ sheet: z.string().min(1).describe(t('schema.destSheet')) }), z.enum(['start', 'end'])])
  .default('end')
  .describe(t('schema.condTarget'));
const zCopy = z.boolean().default(false).describe(t('schema.condCopy'));

/** Копия строк в тот же лист не имеет смысла: появились бы дубли рядом с исходными. */
function checkCopy(p: { copy: boolean; to: unknown }): void {
  if (p.copy && typeof p.to === 'string') throw new OpError('copyNeedsSheet');
}

/** Перенос «на этот же лист» дописал бы строки в конец и сдвинул номера — просим назвать другой лист. */
function checkOtherSheet(wb: Workbook, sheet: number, to: unknown): void {
  if (!to || typeof to !== 'object') return;
  let dest: number;
  try {
    dest = wb.sheetId((to as { sheet: string }).sheet);
  } catch {
    return; // листа ещё нет — его создаст сама операция
  }
  if (dest === sheet) throw new OpError('keySameSheet');
}

// ───────────────────────── каждая N-я строка ─────────────────────────

export const moveEveryNth = defineOp({
  name: 'moveEveryNth',
  title: t('op.moveEveryNth.title'),
  description: t('op.moveEveryNth.desc'),
  schema: z.object({
    sheet: zSheet,
    step: z.number().int().min(2).describe(t('schema.nthStep')),
    start: z.number().int().min(1).optional().describe(t('schema.nthStart')),
    to: zTo,
    copy: zCopy,
  }),
  check(wb, p) {
    checkCopy(p);
    checkOtherSheet(wb, wb.sheetId(p.sheet), p.to);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const start = p.start ?? p.step;
    const list: number[] = [];
    for (let r = first + start - 1; r < rows; r += p.step) list.push(r);
    return moveMatchedRows(wb, sheet, list, p.to, p.copy, t('cond.everyNth', { step: p.step, start }));
  },
});

// ───────────────────────── самые большие и самые маленькие ─────────────────────────

export const moveTopRows = defineOp({
  name: 'moveTopRows',
  title: t('op.moveTopRows.title'),
  description: t('op.moveTopRows.desc'),
  schema: z.object({
    sheet: zSheet,
    column: zColumn,
    count: z.number().int().min(1).describe(t('schema.topCount')),
    which: z.enum(['largest', 'smallest']).default('largest').describe(t('schema.topWhich')),
    to: zTo,
    copy: zCopy,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    wb.resolveColumn(sheet, p.column);
    checkCopy(p);
    checkOtherSheet(wb, sheet, p.to);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const col = wb.resolveColumn(sheet, p.column);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const found: { row: number; n: number }[] = [];
    for (let r = first; r < rows; r++) {
      const n = asNumber(wb.value(sheet, r, col));
      if (n !== null) found.push({ row: r, n });
    }
    const dir = p.which === 'largest' ? -1 : 1;
    // При равных значениях раньше идёт та строка, что стоит выше.
    found.sort((a, b) => dir * (a.n - b.n) || a.row - b.row);
    const cond = t(p.which === 'largest' ? 'cond.topLargest' : 'cond.topSmallest', { col: wb.colLabel(sheet, col), count: p.count });
    const res = moveMatchedRows(wb, sheet, found.slice(0, p.count).map((x) => x.row), p.to, p.copy, cond);
    const textRows = rows - first - found.length;
    if (textRows > 0) res.notes.push(t('note.topSkipped', { n: textRows, col: wb.colLabel(sheet, col) }));
    return res;
  },
});

// ───────────────────────── строки со словом ─────────────────────────

const WORD_SPLIT = /[^\p{L}\p{N}]+/u;

/**
 * Есть ли слова в тексте ячейки. exact — подстрока как написана, иначе слова по основе:
 * «молоком» находит «Молоко 3,2%». Все слова должны быть в одной ячейке.
 */
export function textMatcher(text: string, exact: boolean): (cell: string) => boolean {
  const whole = norm(text);
  if (exact) return (cell) => norm(cell).includes(whole);
  const stems = whole.split(WORD_SPLIT).filter(Boolean).map(stem);
  if (stems.length === 0) return (cell) => norm(cell).includes(whole);
  return (cell) => {
    const words = norm(cell).split(WORD_SPLIT).filter(Boolean);
    return stems.every((s) => words.some((w) => w === s || stem(w) === s));
  };
}

export const moveRowsByText = defineOp({
  name: 'moveRowsByText',
  title: t('op.moveRowsByText.title'),
  description: t('op.moveRowsByText.desc'),
  schema: z.object({
    sheet: zSheet,
    text: z.string().trim().min(1).describe(t('schema.findText')),
    exact: z.boolean().default(false).describe(t('schema.findExact')),
    columns: z.array(zColumn).optional().describe(t('schema.findColumns')),
    to: zTo,
    copy: zCopy,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    for (const c of p.columns ?? []) wb.resolveColumn(sheet, c);
    checkCopy(p);
    checkOtherSheet(wb, sheet, p.to);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows, cols } = wb.size(sheet);
    const list = p.columns?.length ? [...new Set(p.columns.map((c) => wb.resolveColumn(sheet, c)))] : Array.from({ length: cols }, (_, c) => c);
    const hit = textMatcher(p.text, p.exact);
    const matched: number[] = [];
    for (let r = first; r < rows; r++) {
      const found = list.some((c) => {
        const v = wb.value(sheet, r, c);
        return v !== null && v !== undefined && typeof v !== 'object' && v !== '' && hit(String(v));
      });
      if (found) matched.push(r);
    }
    return moveMatchedRows(wb, sheet, matched, p.to, p.copy, t('cond.hasText', { text: p.text }));
  },
});

// ───────────────────────── столбцы на другой лист ─────────────────────────

export const moveColumnsToSheet = defineOp({
  name: 'moveColumnsToSheet',
  title: t('op.moveColumnsToSheet.title'),
  description: t('op.moveColumnsToSheet.desc'),
  schema: z.object({
    sheet: zSheet,
    columns: z.array(zColumn).min(1).describe(t('schema.columnsToSheet')),
    to: z.object({ sheet: z.string().min(1).describe(t('schema.destSheet')) }).describe(t('schema.toSheetOnly')),
    copy: z.boolean().default(false).describe(t('schema.columnsCopy')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const { cols } = wb.size(sheet);
    for (const ref of p.columns) if (wb.resolveColumn(sheet, ref) >= cols) throw new OpError('columnNotFound', { name: ref.replace(/^#/, '') });
    checkOtherSheet(wb, sheet, p.to);
  },
  apply(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const notes: string[] = [];
    const sel = new Set(p.columns.map((c) => wb.resolveColumn(sheet, c)));
    if (!p.copy) resolveMerges(wb, sheet, 'col', sel, ctx.mergePolicy, notes);
    const list = [...sel].sort((a, b) => a - b);
    const names = list.map((c) => wb.colLabel(sheet, c)).join(', ');
    const { rows } = wb.size(sheet);
    let dest: number;
    try {
      dest = wb.sheetId(p.to.sheet);
    } catch {
      dest = wb.addSheet(p.to.sheet);
    }
    const at = wb.size(dest).cols;
    if (at > 0) notes.push(t('note.columnsByRow', { sheet: wb.sheetName(dest) }));
    if (p.copy) {
      const allRows = Array.from({ length: rows }, (_, r) => r);
      // Формулы копии по-прежнему считают по исходному листу: ссылки вне блока получают имя листа.
      const clip = buildClip(wb, sheet, 'cols', allRows, list, 0, at, true);
      pasteClip.apply(wb, { sheet: wb.sheetName(dest), mode: 'cells', row: 0, col: at, clip, from: '' }, ctx);
    } else {
      const widths = list.map((c) => wb.meta.get(sheet)!.colWidths.get(c));
      relocate(wb, {
        sources: list.map((c) => ({ sheet, rect: { r1: 0, c1: c, r2: rows - 1, c2: c } })),
        map: (x) => ({ sheet: dest, row: x.row, col: at + list.indexOf(x.col) }),
      });
      const m = wb.metaW(dest);
      widths.forEach((w, i) => w !== undefined && m.colWidths.set(at + i, w));
      removeAxisItems(wb, sheet, 'col', list);
    }
    return {
      description: t(p.copy ? 'op.moveColumnsToSheet.copied' : 'op.moveColumnsToSheet.done', { cols: names, sheet: wb.sheetName(dest) }),
      overwritten: 0,
      notes,
    };
  },
});

// ───────────────────────── пустые столбцы ─────────────────────────

export const moveBlankColumns = defineOp({
  name: 'moveBlankColumns',
  title: t('op.moveBlankColumns.title'),
  description: t('op.moveBlankColumns.desc'),
  schema: z.object({ sheet: zSheet, to: z.enum(['start', 'end']).default('end').describe(t('schema.blankColumnsTo')) }),
  check(wb, p) {
    wb.sheetId(p.sheet);
  },
  apply(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows, cols } = wb.size(sheet);
    const blank = new Set<number>();
    for (let c = 0; c < cols; c++) {
      let empty = true;
      for (let r = first; r < rows && empty; r++) empty = isEmptyContent(wb.raw(sheet, r, c));
      if (empty) blank.add(c);
    }
    if (blank.size === 0 || blank.size === cols) return { description: t('op.moveBlankColumns.none'), overwritten: 0, notes: [] };
    const names = [...blank].map((c) => wb.colLabel(sheet, c)).join(', ');
    const notes: string[] = [];
    resolveMerges(wb, sheet, 'col', blank, ctx.mergePolicy, notes);
    moveAxisBlocks(wb, sheet, 'col', [...blank].sort((a, b) => a - b), p.to === 'start' ? 0 : cols);
    return {
      description: t('op.moveBlankColumns.done', { cols: names, where: t(p.to === 'start' ? 'where.start' : 'where.end') }),
      overwritten: 0,
      notes,
    };
  },
});
