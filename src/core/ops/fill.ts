// Перемещения значений внутри листа: из столбца в столбец (в пустые ячейки), сдвиг вверх без пустых,
// группировка одинаковых строк и раскладка строк по листам.
import { z } from 'zod';
import { colToLetters } from '../address';
import { OpError } from '../errors';
import { t } from '../i18n';
import { remapAxis } from '../meta';
import { copyCells, relocate } from '../relocate';
import { isEmptyContent } from '../workbook';
import { checkNoRowMerges } from './axis';
import { zColumn, zSheet } from './common';
import { matchedRows, moveRowsByCondition, zCondition } from './condition';
import { normKey } from './keys';
import { defineOp } from './types';

// ───────────────────────── из столбца в столбец ─────────────────────────

export const moveValuesBetweenColumns = defineOp({
  name: 'moveValuesBetweenColumns',
  title: t('op.moveValuesBetweenColumns.title'),
  description: t('op.moveValuesBetweenColumns.desc'),
  schema: z.object({
    sheet: zSheet,
    from: zColumn.describe(t('schema.valuesFrom')),
    to: zColumn.describe(t('schema.valuesTo')),
    fill: z.enum(['empty', 'all']).default('empty').describe(t('schema.keyFill')),
    copy: z.boolean().default(false).describe(t('schema.valuesCopy')),
    conditions: z.array(zCondition).optional().describe(t('schema.valuesWhere')),
    join: z.enum(['and', 'or']).default('and').describe(t('schema.join')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const a = wb.resolveColumn(sheet, p.from);
    const b = wb.resolveColumn(sheet, p.to);
    if (a === b) throw new OpError('sameColumn');
    for (const c of p.conditions ?? []) wb.resolveColumn(sheet, c.column);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const from = wb.resolveColumn(sheet, p.from);
    const to = wb.resolveColumn(sheet, p.to);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const rowList = p.conditions?.length
      ? matchedRows(wb, sheet, p.conditions, p.join)
      : Array.from({ length: Math.max(rows - first, 0) }, (_, i) => first + i);
    const move: number[] = [];
    let busy = 0;
    for (const r of rowList) {
      if (isEmptyContent(wb.raw(sheet, r, from))) continue;
      if (p.fill === 'empty' && !isEmptyContent(wb.raw(sheet, r, to))) {
        busy++;
        continue;
      }
      move.push(r);
    }
    const names = { from: wb.colLabel(sheet, from), to: wb.colLabel(sheet, to) };
    const notes = busy > 0 ? [t('note.busy', { n: busy })] : [];
    if (move.length === 0) return { description: t('op.moveValuesBetweenColumns.none', names), overwritten: 0, notes };
    let overwritten = 0;
    if (p.copy) {
      for (const r of move) overwritten += copyCells(wb, { sheet, rect: { r1: r, c1: from, r2: r, c2: from } }, { sheet, row: r, col: to }).overwritten;
    } else {
      overwritten = relocate(wb, {
        sources: move.map((r) => ({ sheet, rect: { r1: r, c1: from, r2: r, c2: from } })),
        map: (x) => ({ sheet, row: x.row, col: to }),
      }).overwritten;
    }
    return {
      description: t(p.copy ? 'op.moveValuesBetweenColumns.copied' : 'op.moveValuesBetweenColumns.done', { ...names, count: move.length }),
      overwritten,
      notes,
    };
  },
});

// ───────────────────────── сдвиг вверх без пустых ─────────────────────────

export const packColumn = defineOp({
  name: 'packColumn',
  title: t('op.packColumn.title'),
  description: t('op.packColumn.desc'),
  schema: z.object({
    sheet: zSheet,
    columns: z.array(zColumn).optional().describe(t('schema.packColumns')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    for (const c of p.columns ?? []) wb.resolveColumn(sheet, c);
    checkNoRowMerges(wb, sheet);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows, cols } = wb.size(sheet);
    const list = p.columns?.length ? [...new Set(p.columns.map((c) => wb.resolveColumn(sheet, c)))] : Array.from({ length: cols }, (_, c) => c);
    const dest = new Map<string, number>();
    const sources: { sheet: number; rect: { r1: number; c1: number; r2: number; c2: number } }[] = [];
    for (const c of list) {
      let next = first;
      for (let r = first; r < rows; r++) {
        if (isEmptyContent(wb.raw(sheet, r, c))) continue;
        if (next !== r) {
          dest.set(`${r}:${c}`, next);
          sources.push({ sheet, rect: { r1: r, c1: c, r2: r, c2: c } });
        }
        next++;
      }
    }
    const cl = list.map((c) => wb.colLabel(sheet, c)).join(', ');
    if (sources.length === 0) return { description: t('op.packColumn.none', { cols: cl }), overwritten: 0, notes: [] };
    // Ячейки двигаются только вверх, внутри своего столбца, поэтому затирать нечего: выше стоят только пустые.
    relocate(wb, { sources, map: (x) => ({ sheet, row: dest.get(`${x.row}:${x.col}`) ?? x.row, col: x.col }) });
    return { description: t('op.packColumn.done', { cols: cl, count: sources.length }), overwritten: 0, notes: [] };
  },
});

// ───────────────────────── группировка одинаковых ─────────────────────────

export const groupRows = defineOp({
  name: 'groupRows',
  title: t('op.groupRows.title'),
  description: t('op.groupRows.desc'),
  schema: z.object({ sheet: zSheet, column: zColumn }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    wb.resolveColumn(sheet, p.column);
    checkNoRowMerges(wb, sheet);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const col = wb.resolveColumn(sheet, p.column);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const data = Array.from({ length: Math.max(rows - first, 0) }, (_, i) => i);
    // Группы идут в порядке первого появления; строки без значения — в самом конце. Внутри группы порядок прежний.
    const order = new Map<string, number>();
    const rank = data.map((i) => {
      const k = normKey(wb.value(sheet, first + i, col));
      if (!k) return Infinity;
      if (!order.has(k)) order.set(k, order.size);
      return order.get(k)!;
    });
    const sorted = [...data].sort((a, b) => rank[a] - rank[b] || a - b);
    const newPos = Array.from({ length: rows }, (_, i) => i);
    sorted.forEach((oldIdx, pos) => (newPos[first + oldIdx] = first + pos));
    wb.mutate(() => wb.hf.setRowOrder(sheet, newPos));
    remapAxis(wb.metaW(sheet), 'row', (i) => (i < newPos.length ? newPos[i] : i));
    return { description: t('op.groupRows.done', { col: wb.colLabel(sheet, col), count: order.size }), overwritten: 0, notes: [] };
  },
});

// ───────────────────────── разложить по листам ─────────────────────────

export const MAX_GROUPS = 100;

/** Имя листа: не длиннее 31 знака, без запрещённых символов. */
export function sheetNameFor(prefix: string, value: string): string {
  const clean = `${prefix}${value}`.replace(/[[\]:*?/\\]/g, ' ').replace(/\s+/g, ' ').trim().replace(/^'+|'+$/g, '');
  return clean.slice(0, 31).trim() || '_';
}

export const splitByColumn = defineOp({
  name: 'splitByColumn',
  title: t('op.splitByColumn.title'),
  description: t('op.splitByColumn.desc'),
  schema: z.object({
    sheet: zSheet,
    column: zColumn,
    prefix: z.string().max(20).optional().describe(t('schema.splitPrefix')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const col = wb.resolveColumn(sheet, p.column);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const groups = new Set<string>();
    for (let r = first; r < wb.size(sheet).rows; r++) {
      const k = normKey(wb.value(sheet, r, col));
      if (k) groups.add(k);
    }
    if (groups.size === 0) throw new OpError('noMatches');
    if (groups.size > MAX_GROUPS) throw new OpError('tooManyGroups', { n: groups.size, max: MAX_GROUPS });
  },
  apply(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const col = wb.resolveColumn(sheet, p.column);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    // Значение группы (как написано в первой строке) и сколько в ней строк.
    const groups = new Map<string, { display: string; count: number }>();
    for (let r = first; r < rows; r++) {
      const v = wb.value(sheet, r, col);
      const k = normKey(v);
      if (!k) continue;
      const g = groups.get(k);
      if (g) g.count++;
      else groups.set(k, { display: String(v).trim(), count: 1 });
    }
    const own = wb.sheetName(sheet).toLowerCase();
    let moved = 0;
    for (const { display, count } of groups.values()) {
      let name = sheetNameFor(p.prefix ?? '', display);
      if (name.toLowerCase() === own) name = `${name.slice(0, 27)} (2)`;
      // Внутри листа строки переносит та же операция, что и «Переместить по условию».
      moveRowsByCondition.apply(
        wb,
        {
          sheet: wb.sheetName(sheet),
          conditions: [{ column: `#${colToLetters(col)}`, op: 'eq', value: display }],
          join: 'and',
          to: { sheet: name },
          copy: false,
        },
        ctx,
      );
      moved += count;
    }
    return {
      description: t('op.splitByColumn.done', { col: wb.colLabel(sheet, col), sheets: groups.size, count: moved }),
      overwritten: 0,
      notes: [],
    };
  },
});
