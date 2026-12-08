// «Переместить по условию»: строки, где …, — на другой лист, в начало или в конец таблицы.
import { z } from 'zod';
import type { CellValue } from 'hyperformula';
import { cellKey } from '../address';
import { t } from '../i18n';
import { OpError } from '../errors';
import { copyCells, relocate } from '../relocate';
import type { Workbook } from '../workbook';
import { moveAxisBlocks, removeAxisItems, zColumn, zSheet } from './common';
import { defineOp, type OpResult } from './types';

export const zCondOp = z.enum(['eq', 'ne', 'gt', 'lt', 'ge', 'le', 'contains', 'notContains', 'startsWith', 'endsWith', 'empty', 'notEmpty']);
export type CondOp = z.infer<typeof zCondOp>;

export const zCondition = z.object({
  column: zColumn,
  op: zCondOp.describe(t('schema.condOp')),
  value: z.union([z.string(), z.number()]).optional().describe(t('schema.condValue')),
});

const schema = z.object({
  sheet: zSheet,
  conditions: z.array(zCondition).min(1),
  join: z.enum(['and', 'or']).default('and').describe(t('schema.join')),
  to: z
    .union([z.object({ sheet: z.string().min(1).describe(t('schema.destSheet')) }), z.enum(['start', 'end'])])
    .describe(t('schema.condTarget')),
  copy: z.boolean().default(false).describe(t('schema.condCopy')),
});

/**
 * Удовлетворяет ли значение ячейки условию.
 * cell — вычисленное значение (число, строка, логическое, ошибка или null для пустой ячейки).
 * value — то, что ввёл пользователь или ИИ: «0», 0, «отгружен», «01.02.2026».
 */
export function matchCondition(cell: CellValue, op: CondOp, value: string | number | undefined): boolean {
  const empty = cell === null || cell === undefined || cell === '';
  if (op === 'empty') return empty;
  if (op === 'notEmpty') return !empty; // ошибка формулы (#ДЕЛ/0!) — тоже «не пусто»
  if (empty) return op === 'ne' || op === 'notContains' ? !isBlankValue(value) : op === 'eq' && isBlankValue(value);

  const a = asNumber(cell);
  const b = asNumber(value);
  const ta = asText(cell);
  const tb = asText(value);
  switch (op) {
    case 'eq':
      return a !== null && b !== null ? a === b : ta === tb;
    case 'ne':
      return a !== null && b !== null ? a !== b : ta !== tb;
    // «Больше/меньше» — только для чисел и дат: алфавитное сравнение текста давало бы
    // неожиданные переносы строк, поэтому для текста условие не выполняется.
    case 'gt':
      return a !== null && b !== null && a > b;
    case 'lt':
      return a !== null && b !== null && a < b;
    case 'ge':
      return a !== null && b !== null && a >= b;
    case 'le':
      return a !== null && b !== null && a <= b;
    case 'contains':
      return tb !== '' && ta.includes(tb);
    case 'notContains':
      return tb === '' || !ta.includes(tb);
    case 'startsWith':
      return tb !== '' && ta.startsWith(tb);
    case 'endsWith':
      return tb !== '' && ta.endsWith(tb);
  }
  return false;
}

const isBlankValue = (v: string | number | undefined) => v === undefined || String(v).trim() === '';

/** Текст для сравнения: без регистра, лишних пробелов, «ё» = «е». */
function asText(v: unknown): string {
  const s = typeof v === 'object' && v !== null && 'value' in v ? String((v as { value: unknown }).value) : String(v ?? '');
  return s.trim().replace(/\s+/g, ' ').toLowerCase().replace(/ё/g, 'е');  // i18n-ok: регулярное выражение
}

/** Число из числа, «1 234,5», «12.5» или даты «05.03.2026» (как серийный номер Excel). */
function asNumber(v: unknown): number | null {
  if (typeof v === 'number') return v;
  if (typeof v !== 'string') return null;
  const s = v.trim().replace(/[\s  ]/g, '');
  if (/^-?\d+([.,]\d+)?$/.test(s)) return Number(s.replace(',', '.'));
  const d = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(s);
  if (d) return (Date.UTC(+d[3], +d[2] - 1, +d[1]) - Date.UTC(1899, 11, 30)) / 86_400_000;
  return null;
}

export type Condition = z.infer<typeof zCondition>;

/** Строки (с нуля, без строки заголовков), удовлетворяющие условиям. */
export function matchedRows(wb: Workbook, sheet: number, conditions: Condition[], join: 'and' | 'or'): number[] {
  const first = wb.hasHeader(sheet) ? 1 : 0;
  const { rows } = wb.size(sheet);
  const conds = conditions.map((c) => ({ ...c, col: wb.resolveColumn(sheet, c.column) }));
  const out: number[] = [];
  for (let r = first; r < rows; r++) {
    const hits = conds.map((c) => matchCondition(wb.value(sheet, r, c.col), c.op, c.value));
    if (join === 'or' ? hits.some(Boolean) : hits.every(Boolean)) out.push(r);
  }
  return out;
}

export function condLabel(wb: Workbook, sheet: number, c: z.infer<typeof zCondition>): string {
  const col = wb.colLabel(sheet, wb.resolveColumn(sheet, c.column));
  return t(`cond.${c.op}`, { col, value: c.value ?? '' });
}

export const moveRowsByCondition = defineOp({
  name: 'moveRowsByCondition',
  title: t('op.moveRowsByCondition.title'),
  description: t('op.moveRowsByCondition.desc'),
  schema,
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    for (const c of p.conditions) wb.resolveColumn(sheet, c.column);
    if (p.copy && typeof p.to === 'string') throw new OpError('copyNeedsSheet');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const matched = matchedRows(wb, sheet, p.conditions, p.join);
    const cond = p.conditions
      .map((c) => condLabel(wb, sheet, c))
      .join(t(p.join === 'or' ? 'op.moveRowsByCondition.or' : 'op.moveRowsByCondition.and'));

    return moveMatchedRows(wb, sheet, matched, p.to, p.copy, cond);
  },
});

/** Переносит найденные строки на другой лист, в начало или в конец (или копирует на лист). Общая часть для условий и ключей. */
export function moveMatchedRows(
  wb: Workbook,
  sheet: number,
  matched: number[],
  to: 'start' | 'end' | { sheet: string },
  copy: boolean,
  cond: string,
): OpResult {
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows, cols } = wb.size(sheet);
    if (matched.length === 0) {
      return { description: t(copy ? 'op.moveRowsByCondition.noneCopy' : 'op.moveRowsByCondition.none', { cond }), overwritten: 0, notes: [] };
    }

    if (to === 'start' || to === 'end') {
      moveAxisBlocks(wb, sheet, 'row', matched, to === 'start' ? first : rows);
      const where = t(to === 'start' ? 'where.start' : 'where.end');
      return {
        description: t('op.moveRowsByCondition.done', { cond, where, count: matched.length }),
        overwritten: 0,
        notes: [],
      };
    }

    // На другой лист: создаём его (с копией заголовков), дописываем строки в конец, источник «схлопываем».
    let dest: number;
    let destStart: number;
    try {
      dest = wb.sheetId(to.sheet);
      destStart = wb.size(dest).rows;
    } catch {
      dest = wb.addSheet(to.sheet);
      destStart = 0;
      if (first === 1) {
        const header = Array.from({ length: cols }, (_, c) => wb.raw(sheet, 0, c));
        wb.mutate(() => wb.hf.setCellContents({ sheet: dest, row: 0, col: 0 }, [header]));
        const sm = wb.meta.get(sheet)!;
        const dm = wb.metaW(dest);
        for (let c = 0; c < cols; c++) {
          const cm = sm.cells.get(cellKey(0, c));
          if (cm) dm.cells.set(cellKey(0, c), structuredClone(cm));
          const w = sm.colWidths.get(c);
          if (w !== undefined) dm.colWidths.set(c, w);
        }
        destStart = 1;
      }
    }

    const destRow = new Map(matched.map((r, i) => [r, destStart + i]));
    const last = Math.max(cols - 1, 0);
    if (copy) {
      // Копия: источник не трогаем; относительные ссылки в формулах сдвигаются, как при «Копировать».
      let overwritten = 0;
      for (const [r, dr] of destRow) overwritten += copyCells(wb, { sheet, rect: { r1: r, c1: 0, r2: r, c2: last } }, { sheet: dest, row: dr, col: 0 }).overwritten;
      return {
        description: t('op.moveRowsByCondition.copied', { cond, where: t('where.sheet', { sheet: wb.sheetName(dest) }), count: matched.length }),
        overwritten,
        notes: [],
      };
    }
    const { overwritten } = relocate(wb, {
      sources: matched.map((r) => ({ sheet, rect: { r1: r, c1: 0, r2: r, c2: last } })),
      map: (x) => ({ sheet: dest, row: destRow.get(x.row)!, col: x.col }),
    });
    const heights = wb.meta.get(sheet)!.rowHeights;
    for (const [r, dr] of destRow) {
      const h = heights.get(r);
      if (h !== undefined) wb.metaW(dest).rowHeights.set(dr, h);
    }

    // Убираем опустевшие строки источника.
    removeAxisItems(wb, sheet, 'row', matched);

    return {
      description: t('op.moveRowsByCondition.done', {
        cond,
        where: t('where.sheet', { sheet: wb.sheetName(dest) }),
        count: matched.length,
      }),
      overwritten,
      notes: [],
    };
}
