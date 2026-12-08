// Наведение порядка в таблице: дубликаты, пустые строки, строки по номерам, куски по N строк,
// пустые ячейки значением сверху. Строки уезжают тем же способом, что и «Переместить по условию».
import { z } from 'zod';
import { OpError } from '../errors';
import { t } from '../i18n';
import { isEmptyContent } from '../workbook';
import { zColumn, zSheet, rowsLabel } from './common';
import { expandRows, zRowSpec } from './axis';
import { moveMatchedRows } from './condition';
import { MAX_GROUPS, sheetNameFor } from './fill';
import { normKey } from './keys';
import { defineOp } from './types';

/** Куда отправить отобранные строки: {sheet: имя}, «start» или «end». */
const zTo = z
  .union([z.object({ sheet: z.string().min(1).describe(t('schema.destSheet')) }), z.enum(['start', 'end'])])
  .default('end')
  .describe(t('schema.condTarget'));

const zCopy = z.boolean().default(false).describe(t('schema.condCopy'));

function checkCopy(p: { copy: boolean; to: unknown }): void {
  if (p.copy && typeof p.to === 'string') throw new OpError('copyNeedsSheet');
}

// ───────────────────────── дубликаты ─────────────────────────

export const moveDuplicates = defineOp({
  name: 'moveDuplicates',
  title: t('op.moveDuplicates.title'),
  description: t('op.moveDuplicates.desc'),
  schema: z.object({
    sheet: zSheet,
    key: zColumn.optional().describe(t('schema.dupKey')),
    keep: z.enum(['first', 'last']).default('first').describe(t('schema.dupKeep')),
    to: zTo,
    copy: zCopy,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    if (p.key) wb.resolveColumn(sheet, p.key);
    checkCopy(p);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const col = p.key ? wb.resolveColumn(sheet, p.key) : -1;
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows, cols } = wb.size(sheet);
    const keyOf = (r: number): string => {
      if (col >= 0) return normKey(wb.value(sheet, r, col));
      const parts = Array.from({ length: cols }, (_, c) => normKey(wb.value(sheet, r, c)));
      return parts.every((x) => !x) ? '' : parts.join('\u0001');
    };
    // Какие строки — повторы: при keep=first остаются первые, при last — последние.
    const order = Array.from({ length: Math.max(rows - first, 0) }, (_, i) => first + i);
    if (p.keep === 'last') order.reverse();
    const seen = new Set<string>();
    const dup: number[] = [];
    for (const r of order) {
      const k = keyOf(r);
      if (!k) continue; // строки без ключа дубликатами не считаются
      if (seen.has(k)) dup.push(r);
      else seen.add(k);
    }
    dup.sort((a, b) => a - b);
    const cond = col >= 0 ? t('cond.duplicates', { col: wb.colLabel(sheet, col) }) : t('cond.duplicatesRow');
    return moveMatchedRows(wb, sheet, dup, p.to, p.copy, cond);
  },
});

// ───────────────────────── пустые строки ─────────────────────────

export const moveBlankRows = defineOp({
  name: 'moveBlankRows',
  title: t('op.moveBlankRows.title'),
  description: t('op.moveBlankRows.desc'),
  schema: z.object({ sheet: zSheet, to: zTo, copy: zCopy }),
  check(wb, p) {
    wb.sheetId(p.sheet);
    checkCopy(p);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows, cols } = wb.size(sheet);
    const blank: number[] = [];
    for (let r = first; r < rows; r++) {
      let empty = true;
      for (let c = 0; c < cols && empty; c++) empty = isEmptyContent(wb.raw(sheet, r, c));
      if (empty) blank.push(r);
    }
    return moveMatchedRows(wb, sheet, blank, p.to, p.copy, t('cond.blankRow'));
  },
});

// ───────────────────────── строки по номерам на другой лист ─────────────────────────

export const moveRowsToSheet = defineOp({
  name: 'moveRowsToSheet',
  title: t('op.moveRowsToSheet.title'),
  description: t('op.moveRowsToSheet.desc'),
  schema: z.object({
    sheet: zSheet,
    rows: z.array(zRowSpec).min(1).describe(t('schema.rows')),
    to: z.object({ sheet: z.string().min(1).describe(t('schema.destSheet')) }).describe(t('schema.toSheetOnly')),
    copy: zCopy,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const list = expandRows(p.rows);
    const { rows: n } = wb.size(sheet);
    for (const r of list) if (r >= n) throw new OpError('rowOutOfRange', { row: r + 1, sheet: wb.sheetName(sheet) });
    if (wb.hasHeader(sheet) && list.includes(0)) throw new OpError('headerRowNotMovable');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const list = expandRows(p.rows);
    return moveMatchedRows(wb, sheet, list, p.to, p.copy, t('cond.rowNumbers', { rows: rowsLabel(list) }));
  },
});

// ───────────────────────── куски по N строк ─────────────────────────

export const splitByCount = defineOp({
  name: 'splitByCount',
  title: t('op.splitByCount.title'),
  description: t('op.splitByCount.desc'),
  schema: z.object({
    sheet: zSheet,
    count: z.number().int().min(1).describe(t('schema.splitCount')),
    prefix: z.string().max(20).optional().describe(t('schema.splitPrefix')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const data = wb.size(sheet).rows - first;
    if (data <= p.count) throw new OpError('splitNothing', { count: p.count });
    const parts = Math.ceil(data / p.count);
    if (parts > MAX_GROUPS) throw new OpError('tooManyGroups', { n: parts, max: MAX_GROUPS });
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const data = wb.size(sheet).rows - first;
    const parts = Math.ceil(data / p.count);
    const own = wb.sheetName(sheet).toLowerCase();
    const base = p.prefix ?? t('op.splitByCount.prefix');
    let moved = 0;
    // Первый кусок остаётся на листе; каждый следующий по очереди уезжает на свой лист.
    for (let i = 1; i < parts; i++) {
      const start = first + p.count;
      const end = Math.min(start + p.count, wb.size(sheet).rows);
      const matched = Array.from({ length: end - start }, (_, k) => start + k);
      let name = sheetNameFor(base, String(i + 1));
      if (name.toLowerCase() === own) name = `${name.slice(0, 27)} (2)`;
      moveMatchedRows(wb, sheet, matched, { sheet: name }, false, t('cond.part', { n: i + 1 }));
      moved += matched.length;
    }
    return { description: t('op.splitByCount.done', { count: p.count, sheets: parts - 1, rows: moved }), overwritten: 0, notes: [] };
  },
});

// ───────────────────────── пустые ячейки значением сверху ─────────────────────────

export const fillDown = defineOp({
  name: 'fillDown',
  title: t('op.fillDown.title'),
  description: t('op.fillDown.desc'),
  schema: z.object({
    sheet: zSheet,
    columns: z.array(zColumn).optional().describe(t('schema.fillColumns')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    for (const c of p.columns ?? []) wb.resolveColumn(sheet, c);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows, cols } = wb.size(sheet);
    const list = p.columns?.length ? [...new Set(p.columns.map((c) => wb.resolveColumn(sheet, c)))] : Array.from({ length: cols }, (_, c) => c);
    const writes: { row: number; col: number; value: string | number | boolean }[] = [];
    for (const c of list) {
      let last: string | number | boolean | null = null;
      for (let r = first; r < rows; r++) {
        if (!isEmptyContent(wb.raw(sheet, r, c))) {
          const v = wb.value(sheet, r, c);
          last = v === null || v === undefined || typeof v === 'object' || v === '' ? null : v;
        } else if (last !== null) writes.push({ row: r, col: c, value: last });
      }
    }
    const cl = list.map((c) => wb.colLabel(sheet, c)).join(', ');
    if (writes.length === 0) return { description: t('op.fillDown.none', { cols: cl }), overwritten: 0, notes: [] };
    wb.mutate(() => {
      for (const w of writes) wb.hf.setCellContents({ sheet, row: w.row, col: w.col }, w.value);
    });
    return { description: t('op.fillDown.done', { cols: cl, count: writes.length }), overwritten: 0, notes: [] };
  },
});
