// «Переместить по условию»: строки, где …, — на другой лист, в начало или в конец таблицы.
import { compilePattern } from '../criteria';
import { z } from 'zod';
import type { CellValue, RawCellContent } from 'hyperformula';
import { cellKey } from '../address';
import { t } from '../i18n';
import { OpError } from '../errors';
import { shiftRelative } from '../formula-refs';
import { relocate } from '../relocate';
import type { Workbook } from '../workbook';
import { moveAxisBlocks, removeAxisItems, zSheet } from './common';
import { zCondition, type CondOp, type Condition } from '../condition-schema';
import { defineOp, type OpResult } from './types';

export { zCondition };

/** Куда отправить отобранные строки: на лист, в начало, в конец, перед строкой или после строки с номером. */
export const zRowsTo = z
  .union([
    z.object({ sheet: z.string().min(1).describe(t('schema.destSheet')) }),
    z.object({ before: z.number().int().min(1) }),
    z.object({ after: z.number().int().min(1) }),
    z.enum(['start', 'end']),
  ])
  .describe(t('schema.condTarget'));
export type RowsTo = z.infer<typeof zRowsTo>;

/** Копия строк в тот же лист не имеет смысла: появились бы дубли рядом с исходными. */
export function checkRowsTo(wb: Workbook, sheet: number, p: { copy: boolean; to: RowsTo }): void {
  const { to } = p;
  if (typeof to === 'object' && 'sheet' in to) return;
  if (p.copy) throw new OpError('copyNeedsSheet');
  if (typeof to === 'string') return;
  const row = 'before' in to ? to.before : to.after;
  // Над заголовком строкам не место: таблица осталась бы без названий столбцов.
  if ('before' in to && row === 1) throw new OpError('aboveHeader');
  if (row > wb.size(sheet).rows) throw new OpError('rowOutOfRange', { row, sheet: wb.sheetName(sheet) });
}

const schema = z.object({
  sheet: zSheet,
  conditions: z.array(zCondition).min(1),
  join: z.enum(['and', 'or']).default('and').describe(t('schema.join')),
  to: zRowsTo,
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
  if (op==='number') return typeof cell==='number';
  if (op==='text') return typeof cell==='string'&&!empty;
  if (op==='error') return !!cell&&typeof cell==='object';
  if(op==='inList'||op==='notInList') return !empty && (String(value??'').split(';').map(asText).includes(asText(cell)) === (op==='inList'));
  if (op==='between'||op==='period') {
    const limits=String(value??'').split(';').map(asNumber);
    const [lo,hi]=limits, n=asNumber(cell);
    if(limits.length!==2||lo===null||hi===null||lo>hi) throw new OpError('badBounds');
    return n!==null && n>=lo && (op==='period' ? n<hi+1 : n<=hi);
  }
  if (op==='mask'||op==='regex') return !empty&&compilePattern(String(value??''),op==='mask')(String(cell));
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
export function asNumber(v: unknown): number | null {
  if (typeof v === 'number') return v;
  if (typeof v !== 'string') return null;
  const s = v.trim().replace(/[\s  ]/g, '');
  if (/^-?\d+([.,]\d+)?$/.test(s)) return Number(s.replace(',', '.'));
  const d = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(s);
  if (d) {
    const date=new Date(Date.UTC(+d[3], +d[2]-1, +d[1]));
    if(date.getUTCFullYear()!==+d[3]||date.getUTCMonth()!==+d[2]-1||date.getUTCDate()!==+d[1])return null;
    return (date.getTime()-Date.UTC(1899,11,30))/86_400_000;
  }
  return null;
}

// Единый предикат для строк книги и снимков открытых таблиц. Счётчики и шаблон строятся один раз.
export function criterion(c:Condition, first:number, end:number, resolve:(h:string)=>number,
  read:(r:number,col:number)=>CellValue, formula:(r:number,col:number)=>boolean, error?:(r:number,col:number)=>boolean) {
  const col=resolve(c.column);
  if (c.op==='formula') return (row:number)=>formula(row,col);
  if (c.op==='error'&&error) return (row:number)=>error(row,col);
  if (c.op==='duplicate'||c.op==='unique') {
    const counts=new Map<string,number>();
    for(let r=first;r<end;r++){
      const key=asText(read(r,col));
      if(key)counts.set(key,(counts.get(key)??0)+1);
    }
    return (r:number)=>{
      const n=counts.get(asText(read(r,col)))??0;
      return c.op==='duplicate'?n>1:n===1;
    };
  }
  if(c.op==='sameColumn'||c.op==='differentColumn') {
    const other=resolve(String(c.value??''));
    return (row:number)=>(asText(read(row,col))===asText(read(row,other)))===(c.op==='sameColumn');
  }
  if(c.op==='mask'||c.op==='regex'){
    const test=compilePattern(String(c.value??''),c.op==='mask');
    return (row:number)=>{const v=read(row,col);return v!==null&&v!==''&&test(String(v));};
  }
  if(c.op==='between'||c.op==='period') matchCondition(null,c.op,c.value);
  return (row:number)=>matchCondition(read(row,col),c.op,c.value);
}

/** Строки (с нуля, без строки заголовков), удовлетворяющие условиям. */
export function matchedRows(wb: Workbook, sheet: number, conditions: Condition[], join: 'and' | 'or'): number[] {
  const first = wb.hasHeader(sheet) ? 1 : 0;
  const { rows } = wb.size(sheet);
  const conds = conditions.map(c=>criterion(c,first,rows,h=>wb.resolveColumn(sheet,h),
    (r,col)=>wb.value(sheet,r,col),(r,col)=>!!wb.hf.getCellFormula({sheet,row:r,col})));
  const out: number[] = [];
  for (let r = first; r < rows; r++) {
    const hits = conds.map(test=>test(r));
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
    checkRowsTo(wb, sheet, p);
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
  to: RowsTo,
  copy: boolean,
  cond: string,
): OpResult {
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    if (matched.length === 0) {
      return { description: t(copy ? 'op.moveRowsByCondition.noneCopy' : 'op.moveRowsByCondition.none', { cond }), overwritten: 0, notes: [] };
    }

    if (typeof to === 'string' || !('sheet' in to)) {
      // Место «перед строкой 1» — это под заголовком: строка заголовков остаётся первой.
      const at = to === 'start' ? first : to === 'end' ? rows : Math.max('before' in to ? to.before - 1 : to.after, first);
      moveAxisBlocks(wb, sheet, 'row', matched, at);
      const where =
        to === 'start' || to === 'end' ? t(to === 'start' ? 'where.start' : 'where.end') : 'before' in to ? t('where.beforeRow', { row: to.before }) : t('where.afterRow', { row: to.after });
      return {
        description: t('op.moveRowsByCondition.done', { cond, where, count: matched.length }),
        overwritten: 0,
        notes: [],
      };
    }

    const { overwritten, names } = sendRows(wb, sheet, [{ rows: matched, sheet: to.sheet }], copy);
    return {
      description: t(copy ? 'op.moveRowsByCondition.copied' : 'op.moveRowsByCondition.done', { cond, where: t('where.sheet', { sheet: names[0] }), count: matched.length }),
      overwritten,
      notes: [],
    };
}

/** Лист для строк: существующий или новый с копией строки заголовков. Возвращает id и первую свободную строку. */
function destination(wb: Workbook, sheet: number, name: string): { id: number; start: number } {
  try {
    const id = wb.sheetId(name);
    return { id, start: wb.size(id).rows };
  } catch {
    // листа ещё нет
  }
  const id = wb.addSheet(name);
  if (!wb.hasHeader(sheet)) return { id, start: 0 };
  const { cols } = wb.size(sheet);
  const header = Array.from({ length: cols }, (_, c) => wb.raw(sheet, 0, c));
  wb.mutate(() => wb.hf.setCellContents({ sheet: id, row: 0, col: 0 }, [header]));
  const sm = wb.meta.get(sheet)!;
  const dm = wb.metaW(id);
  for (let c = 0; c < cols; c++) {
    const cm = sm.cells.get(cellKey(0, c));
    if (cm) dm.cells.set(cellKey(0, c), structuredClone(cm));
    const w = sm.colWidths.get(c);
    if (w !== undefined) dm.colWidths.set(c, w);
  }
  return { id, start: 1 };
}

/**
 * Отправляет строки на листы — сразу все группы одним переносом. По одной группе за раз таблица
 * каждый раз сжималась бы заново: 100 листов — 100 проходов по всей книге.
 */
export function sendRows(wb: Workbook, sheet: number, groups: { rows: number[]; sheet: string }[], copy: boolean): { overwritten: number; names: string[] } {
  const { cols } = wb.size(sheet);
  const last = Math.max(cols - 1, 0);
  const free = new Map<number, number>();
  const at = new Map<number, { sheet: number; row: number }>();
  const names = groups.map((g) => {
    const dest = destination(wb, sheet, g.sheet);
    let row = free.get(dest.id) ?? dest.start;
    for (const r of g.rows) at.set(r, { sheet: dest.id, row: row++ });
    free.set(dest.id, row);
    return wb.sheetName(dest.id);
  });
  const heights = wb.meta.get(sheet)!.rowHeights;
  const rows = [...at.keys()];
  let overwritten = 0;
  if (copy) {
    // Копия: источник не трогаем; относительные ссылки в формулах сдвигаются, как при «Копировать».
    // Строки дописываются под таблицей, поэтому затирать нечего; каждый лист пишется одним куском.
    const styles = wb.meta.get(sheet)!.cells;
    const parts = new Map<number, { row: number; grid: RawCellContent[][] }>();
    for (const [r, d] of at) {
      const line = Array.from({ length: cols }, (_, c) => {
        const v = wb.raw(sheet, r, c);
        return typeof v === 'string' && v.startsWith('=') ? shiftRelative(v, d.row - r, 0) : v;
      });
      const part = parts.get(d.sheet);
      if (part) part.grid.push(line);
      else parts.set(d.sheet, { row: d.row, grid: [line] });
    }
    wb.mutate(() => {
      for (const [id, p] of parts) wb.hf.setCellContents({ sheet: id, row: p.row, col: 0 }, p.grid);
    });
    for (const [r, d] of at)
      for (let c = 0; c < cols; c++) {
        const cm = styles.get(cellKey(r, c));
        if (cm) wb.metaW(d.sheet).cells.set(cellKey(d.row, c), structuredClone(cm));
      }
  } else {
    overwritten = relocate(wb, {
      sources: rows.map((r) => ({ sheet, rect: { r1: r, c1: 0, r2: r, c2: last } })),
      map: (x) => ({ ...at.get(x.row)!, col: x.col }),
    }).overwritten;
  }
  for (const [r, d] of at) {
    const h = heights.get(r);
    if (h !== undefined) wb.metaW(d.sheet).rowHeights.set(d.row, h);
  }
  // Убираем опустевшие строки источника.
  if (!copy) removeAxisItems(wb, sheet, 'row', rows);
  return { overwritten, names };
}
