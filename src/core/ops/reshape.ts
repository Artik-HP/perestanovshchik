// Операции, меняющие форму таблицы: собрать листы в один, копия листа, разделить и соединить столбцы,
// список в несколько столбцов, столбцы в строки и обратно, одинаковые строки в одну.
//
// Все они только добавляют: исходные ячейки остаются на месте, а результат появляется
// на новом листе или в новых столбцах рядом. Поэтому потерять данные этими операциями нельзя.
import { z } from 'zod';
import type { CellValue, RawCellContent } from 'hyperformula';
import { cellKey } from '../address';
import { OpError } from '../errors';
import { formatError, formatValue } from '../format';
import { t } from '../i18n';
import { cloneMeta, remapAxis, type CellMeta } from '../meta';
import { protectText } from '../text';
import { buildClip, freeSheetName, pasteClip } from '../transfer';
import { isEmptyContent, type Workbook } from '../workbook';
import { MAX_COLS, MAX_ROWS, zColumn, zSheet } from './common';
import { asNumber } from './condition';
import { sheetNameFor } from './fill';
import { normKey } from './keys';
import { defineOp } from './types';

/** Сколько новых столбцов может создать одна операция: больше — почти всегда ошибка в команде. */
export const MAX_NEW_COLUMNS = 200;
const MAX_PARTS = 50;

export const zResultSheet = z.string().trim().min(1).optional().describe(t('schema.resultSheet'));

// ───────────────────────── общие кусочки ─────────────────────────

export interface OutCell {
  v: RawCellContent;
  /** Оформление исходной ячейки: без него дата превратилась бы в число. */
  style?: CellMeta['style'];
}

export const EMPTY: OutCell = { v: null };

function content(v: CellValue): RawCellContent {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'string') return protectText(v);
  if (typeof v === 'object') return formatError(String((v as { value: unknown }).value));
  return v;
}

/** Ячейка для результата: значение (формулы — уже посчитанные) и её оформление. */
export function outCell(wb: Workbook, sheet: number, row: number, col: number): OutCell {
  return { v: content(wb.value(sheet, row, col)), style: wb.meta.get(sheet)!.cells.get(cellKey(row, col))?.style };
}

/** Больше знаков в ячейке Excel не хранит: такой файл он открыл бы с ошибкой. */
const MAX_TEXT = 32_767;

export function text(v: string, style?: CellMeta['style']): OutCell {
  if (v.length > MAX_TEXT) throw new OpError('cellTooLong', { n: v.length, max: MAX_TEXT });
  return { v: v === '' ? null : protectText(v), style };
}

/** Текст ячейки так, как его видит пользователь: дата — датой, а не числом. */
export function shown(wb: Workbook, sheet: number, row: number, col: number): string {
  const fmt = wb.meta.get(sheet)!.cells.get(cellKey(row, col))?.style?.numFmt;
  return formatValue(wb.value(sheet, row, col), typeof fmt === 'string' ? fmt : undefined).trim();
}

/** Новый лист с готовой таблицей; занятое имя получает «(2)», чужой лист не затирается. */
export function writeSheet(wb: Workbook, name: string, grid: OutCell[][], widths: (number | undefined)[] = []): string {
  const cols = grid.reduce((n, r) => Math.max(n, r.length), 0);
  if (grid.length > MAX_ROWS || cols > MAX_COLS) throw new OpError('resultTooBig', { rows: grid.length, cols });
  const free = freeSheetName(wb, sheetNameFor('', name));
  const id = wb.addSheet(free);
  wb.mutate(() => wb.hf.setSheetContent(id, grid.map((r) => r.map((c) => c.v))));
  const m = wb.metaW(id);
  grid.forEach((r, i) => r.forEach((c, j) => c.style && m.cells.set(cellKey(i, j), { style: structuredClone(c.style) })));
  widths.forEach((w, c) => w !== undefined && m.colWidths.set(c, w));
  return free;
}

/**
 * Вставляет n пустых столбцов перед столбцом at. Объединения и диапазоны правил, которые
 * столбец разрезает, растягиваются — как в Excel.
 */
function insertColumns(wb: Workbook, sheet: number, at: number, n: number): void {
  if (wb.size(sheet).cols + n > MAX_COLS) throw new OpError('resultTooBig', { rows: wb.size(sheet).rows, cols: wb.size(sheet).cols + n });
  wb.mutate(() => wb.hf.addColumns(sheet, [at, n]));
  const m = wb.metaW(sheet);
  const crosses = (r: { c1: number; c2: number }) => r.c1 < at && r.c2 >= at;
  const merges = m.merges.filter(crosses);
  const items = [...m.validations, ...m.condFormats].map((x) => x.rect).filter(crosses);
  const filter = m.autoFilter && crosses(m.autoFilter);
  // Разрезанные прямоугольники remapAxis оставляет прежними — растягиваем их сами (объекты различаем по углам).
  const key = (r: { r1: number; c1: number; r2: number; c2: number }) => `${r.r1}:${r.c1}:${r.r2}:${r.c2}`;
  const wide = new Set([...merges, ...items].map(key));
  remapAxis(m, 'col', (i) => (i >= at ? i + n : i));
  const stretch = <T extends { r1: number; c1: number; r2: number; c2: number }>(r: T): T => (crosses(r) && wide.has(key(r)) ? { ...r, c2: r.c2 + n } : r);
  m.merges = m.merges.map(stretch);
  m.validations = m.validations.map((x) => ({ ...x, rect: stretch(x.rect) }));
  m.condFormats = m.condFormats.map((x) => ({ ...x, rect: stretch(x.rect) }));
  if (filter && m.autoFilter) m.autoFilter = { ...m.autoFilter, c2: m.autoFilter.c2 + n };
}

/** Есть ли формулы среди строк данных: в результате они станут значениями, об этом говорит отчёт. */
export function hasFormulas(wb: Workbook, sheet: number, cols: number[]): boolean {
  const { rows } = wb.size(sheet);
  return cols.some((c) => {
    for (let r = 0; r < rows; r++) if (wb.hf.getCellFormula({ sheet, row: r, col: c })) return true;
    return false;
  });
}

export const allColumns = (wb: Workbook, sheet: number) => Array.from({ length: wb.size(sheet).cols }, (_, c) => c);
export const title = (wb: Workbook, sheet: number, col: number) => wb.colLabel(sheet, col).replace(/^«|»$/g, '');

export function needHeader(wb: Workbook, sheet: number): void {
  if (!wb.hasHeader(sheet)) throw new OpError('needHeader', { sheet: wb.sheetName(sheet) });
}

/** Столбцы операции: существуют в таблице, без повторов, в названном порядке. */
export function columnsIn(wb: Workbook, sheet: number, refs: string[]): number[] {
  const { cols } = wb.size(sheet);
  const list = [...new Set(refs.map((r) => wb.resolveColumn(sheet, r)))];
  refs.forEach((r) => {
    if (wb.resolveColumn(sheet, r) >= cols) throw new OpError('columnNotFound', { name: r.replace(/^#/, '') });
  });
  return list;
}

// ───────────────────────── копия листа ─────────────────────────

export const copySheet = defineOp({
  name: 'copySheet',
  title: t('op.copySheet.title'),
  description: t('op.copySheet.desc'),
  schema: z.object({ sheet: zSheet, name: z.string().trim().min(1).optional().describe(t('schema.copyName')) }),
  check(wb, p) {
    wb.sheetId(p.sheet);
  },
  apply(wb, p, ctx) {
    const sheet = wb.sheetId(p.sheet);
    const { rows, cols } = wb.size(sheet);
    const src = wb.sheetName(sheet);
    const range = (n: number) => Array.from({ length: n }, (_, i) => i);
    const clip = buildClip(wb, sheet, 'sheet', range(rows), range(cols), 0, 0, true);
    clip.sheetName = freeSheetName(wb, p.name ? sheetNameFor('', p.name) : src);
    const res = pasteClip.apply(wb, { mode: 'newSheet', row: 0, col: 0, clip, from: src }, ctx);
    const copy = wb.sheetId(clip.sheetName);
    // Рамки, ширины и объединения бывают и за последней заполненной строкой — берём оформление целиком.
    Object.assign(wb.metaW(copy), cloneMeta(wb.meta.get(sheet)!), { name: clip.sheetName });
    // Копия встаёт сразу после своего листа, а не в конец книги.
    const order = wb.order.filter((x) => x !== copy);
    order.splice(order.indexOf(sheet) + 1, 0, copy);
    wb.order = order;
    return { description: t('op.copySheet.done', { sheet: src, name: clip.sheetName }), overwritten: 0, notes: res.notes };
  },
});

// ───────────────────────── собрать листы в один ─────────────────────────

/** Название столбца для сопоставления: второй «Цена» в листе не склеивается с первым. */
function headerKeys(headers: string[]): string[] {
  const seen = new Map<string, number>();
  return headers.map((h) => {
    const k = normKey(h);
    const n = (seen.get(k) ?? 0) + 1;
    seen.set(k, n);
    return `${k}\u0001${n}`;
  });
}

export const collectSheets = defineOp({
  name: 'collectSheets',
  title: t('op.collectSheets.title'),
  description: t('op.collectSheets.desc'),
  schema: z.object({
    sheets: z.array(z.string().min(1)).optional().describe(t('schema.collectSheets')),
    to: zResultSheet,
    source: z.boolean().default(true).describe(t('schema.collectSource')),
  }),
  check(wb, p) {
    const ids = p.sheets?.map((n) => wb.sheetId(n));
    ids?.forEach((id) => needHeader(wb, id));
    const list = ids ? new Set(ids) : new Set(wb.order.filter((id) => wb.hasHeader(id)));
    if (list.size < 2) throw new OpError('collectNothing');
  },
  apply(wb, p) {
    const ids = p.sheets ? [...new Set(p.sheets.map((n) => wb.sheetId(n)))] : wb.order.filter((id) => wb.hasHeader(id));
    const notes: string[] = [];
    if (!p.sheets) {
      const skipped = wb.order.filter((id) => !ids.includes(id) && wb.size(id).rows > 0).map((id) => `«${wb.sheetName(id)}»`);
      if (skipped.length) notes.push(t('note.collectSkipped', { sheets: skipped.join(', ') }));
    }
    const titles = new Map<string, { cell: OutCell; width?: number }>();
    const tables = ids.map((id) => {
      const headers = wb.headers(id);
      const keys = headerKeys(headers);
      // Столбец без названия и без данных в общую таблицу не берём.
      const cols = keys.map((_, c) => c).filter((c) => {
        if (headers[c]) return true;
        for (let r = 1; r < wb.size(id).rows; r++) if (!isEmptyContent(wb.raw(id, r, c))) return true;
        return false;
      });
      for (const c of cols)
        if (!titles.has(keys[c])) titles.set(keys[c], { cell: outCell(wb, id, 0, c), width: wb.meta.get(id)!.colWidths.get(c) });
      return { id, keys, cols };
    });
    const order = [...titles.keys()];
    const lead: OutCell[] = p.source ? [text(t('op.collectSheets.source'), [...titles.values()][0]?.cell.style)] : [];
    const grid: OutCell[][] = [[...lead, ...order.map((k) => titles.get(k)!.cell)]];
    for (const { id, keys, cols } of tables) {
      const at = new Map(cols.map((c) => [keys[c], c]));
      for (let r = 1; r < wb.size(id).rows; r++) {
        const row = order.map((k) => (at.has(k) ? outCell(wb, id, r, at.get(k)!) : EMPTY));
        if (row.every((c) => c.v === null)) continue;
        grid.push([...(p.source ? [text(wb.sheetName(id))] : []), ...row]);
      }
    }
    if (tables.some((x) => hasFormulas(wb, x.id, x.cols))) notes.push(t('note.valuesOnly'));
    const name = writeSheet(wb, p.to ?? t('op.collectSheets.sheet'), grid, [...(p.source ? [undefined] : []), ...order.map((k) => titles.get(k)!.width)]);
    return { description: t('op.collectSheets.done', { sheets: ids.length, rows: grid.length - 1, sheet: name }), overwritten: 0, notes };
  },
});

// ───────────────────────── разделить столбец ─────────────────────────

/** Число из куска текста: «12», «3,5». Артикул «007» и дата остаются текстом. */
export function piece(s: string): RawCellContent {
  if (s === '') return null;
  return /^-?(?:0|[1-9]\d{0,14})(?:[.,]\d+)?$/.test(s) ? Number(s.replace(',', '.')) : protectText(s);
}

/** «Иванов  Иван Иванович» по пробелу → три части; limit — остаток строки целиком в последней части. */
export function splitText(s: string, separator: string, limit?: number): string[] {
  const parts = separator.trim() === '' ? s.trim().split(/\s+/) : s.split(separator).map((x) => x.trim());
  if (!limit || parts.length <= limit) return parts;
  const glue = separator.trim() === '' ? ' ' : separator;
  return [...parts.slice(0, limit - 1), parts.slice(limit - 1).join(glue)];
}

export const splitColumn = defineOp({
  name: 'splitColumn',
  title: t('op.splitColumn.title'),
  description: t('op.splitColumn.desc'),
  schema: z.object({
    sheet: zSheet,
    column: zColumn,
    separator: z.string().min(1).max(10).default(' ').describe(t('schema.splitSeparator')),
    names: z.array(z.string().trim().min(1)).min(2).max(MAX_PARTS).optional().describe(t('schema.splitNames')),
  }),
  check(wb, p) {
    columnsIn(wb, wb.sheetId(p.sheet), [p.column]);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const col = wb.resolveColumn(sheet, p.column);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const label = wb.colLabel(sheet, col);
    const parts: string[][] = [];
    let width = 1;
    let split = 0;
    for (let r = first; r < rows; r++) {
      const list = splitText(shown(wb, sheet, r, col), p.separator, p.names?.length);
      parts.push(list);
      if (list.length > 1) split++;
      width = Math.max(width, list.length);
    }
    if (split === 0) return { description: t('op.splitColumn.none', { col: label }), overwritten: 0, notes: [] };
    if (width > MAX_PARTS) throw new OpError('tooManyParts', { n: width, max: MAX_PARTS });
    const n = p.names?.length ?? width;
    const base = title(wb, sheet, col);
    insertColumns(wb, sheet, col + 1, n);
    const grid: RawCellContent[][] = parts.map((list) => Array.from({ length: n }, (_, i) => piece(list[i] ?? '')));
    if (first) grid.unshift(Array.from({ length: n }, (_, i) => protectText(p.names?.[i] ?? `${base} ${i + 1}`)));
    wb.mutate(() => wb.hf.setCellContents({ sheet, row: 0, col: col + 1 }, grid));
    const m = wb.metaW(sheet);
    const head = first ? m.cells.get(cellKey(0, col))?.style : undefined;
    const w = m.colWidths.get(col);
    for (let i = 1; i <= n; i++) {
      if (head) m.cells.set(cellKey(0, col + i), { style: structuredClone(head) });
      if (w !== undefined) m.colWidths.set(col + i, w);
    }
    return { description: t('op.splitColumn.done', { col: label, n, count: split }), overwritten: 0, notes: [t('note.originalKept', { col: label })] };
  },
});

// ───────────────────────── соединить столбцы ─────────────────────────

export const joinColumns = defineOp({
  name: 'joinColumns',
  title: t('op.joinColumns.title'),
  description: t('op.joinColumns.desc'),
  schema: z.object({
    sheet: zSheet,
    columns: z.array(zColumn).min(2).describe(t('schema.joinColumns')),
    separator: z.string().max(10).default(' ').describe(t('schema.joinSeparator')),
    name: z.string().trim().min(1).optional().describe(t('schema.joinName')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    if (columnsIn(wb, sheet, p.columns).length < 2) throw new OpError('sameColumn');
    if (p.name && wb.hasHeader(sheet) && wb.headers(sheet).some((h) => normKey(h) === normKey(p.name))) throw new OpError('columnExists', { name: p.name });
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const list = columnsIn(wb, sheet, p.columns);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const names = list.map((c) => wb.colLabel(sheet, c)).join(', ');
    const name = p.name ?? list.map((c) => title(wb, sheet, c)).join(' + ');
    const grid: RawCellContent[][] = [];
    let count = 0;
    if (first) grid.push([protectText(name)]);
    for (let r = first; r < rows; r++) {
      const s = list.map((c) => shown(wb, sheet, r, c)).filter(Boolean).join(p.separator);
      if (s) count++;
      grid.push([s ? protectText(s) : null]);
    }
    const at = Math.max(...list) + 1;
    const head = first ? wb.meta.get(sheet)!.cells.get(cellKey(0, list[0]))?.style : undefined;
    insertColumns(wb, sheet, at, 1);
    wb.mutate(() => wb.hf.setCellContents({ sheet, row: 0, col: at }, grid));
    if (head) wb.metaW(sheet).cells.set(cellKey(0, at), { style: structuredClone(head) });
    return { description: t('op.joinColumns.done', { cols: names, name, count }), overwritten: 0, notes: [] };
  },
});

// ───────────────────────── длинный список в несколько столбцов ─────────────────────────

export const wrapList = defineOp({
  name: 'wrapList',
  title: t('op.wrapList.title'),
  description: t('op.wrapList.desc'),
  schema: z.object({
    sheet: zSheet,
    column: zColumn,
    parts: z.number().int().min(2).max(MAX_PARTS).describe(t('schema.wrapParts')),
    order: z.enum(['down', 'across']).default('down').describe(t('schema.wrapOrder')),
    to: zResultSheet,
  }),
  check(wb, p) {
    columnsIn(wb, wb.sheetId(p.sheet), [p.column]);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const col = wb.resolveColumn(sheet, p.column);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const list: OutCell[] = [];
    for (let r = first; r < rows; r++) {
      const c = outCell(wb, sheet, r, col);
      if (c.v !== null) list.push(c);
    }
    const label = wb.colLabel(sheet, col);
    if (list.length === 0) return { description: t('op.wrapList.none', { col: label }), overwritten: 0, notes: [] };
    const height = Math.ceil(list.length / p.parts);
    const grid: OutCell[][] = Array.from({ length: height }, (_, r) =>
      Array.from({ length: p.parts }, (_, c) => list[p.order === 'down' ? c * height + r : r * p.parts + c] ?? EMPTY),
    );
    if (first) {
      const head = outCell(wb, sheet, 0, col).style;
      grid.unshift(Array.from({ length: p.parts }, (_, i) => text(`${title(wb, sheet, col)} ${i + 1}`, head)));
    }
    const w = wb.meta.get(sheet)!.colWidths.get(col);
    const name = writeSheet(wb, p.to ?? t('op.wrapList.sheet'), grid, Array.from({ length: p.parts }, () => w));
    return { description: t('op.wrapList.done', { col: label, count: list.length, parts: p.parts, sheet: name }), overwritten: 0, notes: [] };
  },
});

// ───────────────────────── столбцы в строки ─────────────────────────

export const columnsToRows = defineOp({
  name: 'columnsToRows',
  title: t('op.columnsToRows.title'),
  description: t('op.columnsToRows.desc'),
  schema: z.object({
    sheet: zSheet,
    columns: z.array(zColumn).min(1).describe(t('schema.unpivotColumns')),
    nameTitle: z.string().trim().min(1).optional().describe(t('schema.unpivotName')),
    valueTitle: z.string().trim().min(1).optional().describe(t('schema.unpivotValue')),
    to: zResultSheet,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    needHeader(wb, sheet);
    columnsIn(wb, sheet, p.columns);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const list = columnsIn(wb, sheet, p.columns);
    const rest = allColumns(wb, sheet).filter((c) => !list.includes(c));
    const { rows } = wb.size(sheet);
    const head = outCell(wb, sheet, 0, list[0]).style;
    const grid: OutCell[][] = [
      [...rest.map((c) => outCell(wb, sheet, 0, c)), text(p.nameTitle ?? t('op.columnsToRows.nameTitle'), head), text(p.valueTitle ?? t('op.columnsToRows.valueTitle'), head)],
    ];
    for (let r = 1; r < rows; r++) {
      for (const c of list) {
        const v = outCell(wb, sheet, r, c);
        if (v.v === null) continue; // пустая ячейка — строки нет: повторять её незачем
        grid.push([...rest.map((x) => outCell(wb, sheet, r, x)), text(title(wb, sheet, c)), v]);
      }
    }
    const names = list.map((c) => wb.colLabel(sheet, c)).join(', ');
    const notes = hasFormulas(wb, sheet, allColumns(wb, sheet)) ? [t('note.valuesOnly')] : [];
    const widths = wb.meta.get(sheet)!.colWidths;
    const name = writeSheet(wb, p.to ?? t('op.columnsToRows.sheet'), grid, rest.map((c) => widths.get(c)));
    return { description: t('op.columnsToRows.done', { cols: names, count: grid.length - 1, sheet: name }), overwritten: 0, notes };
  },
});

// ───────────────────────── строки в столбцы ─────────────────────────

/** Что сделать с несколькими числами в одной ячейке. */
const zHow = z.enum(['sum', 'avg', 'max', 'min', 'count', 'list']).default('sum').describe(t('schema.how'));
type How = z.infer<typeof zHow>;

/** Сводит числа в одно (сумма, среднее…), а тексты перечисляет без повторов: так в одной клетке ничего не пропадает. */
class Cellful {
  constructor(private readonly how: How = 'sum') {}
  private sum = 0;
  private min = Infinity;
  private max = -Infinity;
  private hasText = false;
  private labels: string[] = [];
  private first?: OutCell;
  count = 0;

  add(value: CellValue, cell: OutCell, label: string): void {
    if (cell.v === null) return;
    this.count++;
    this.first ??= cell;
    const n = asNumber(value);
    if (n === null) this.hasText = true;
    else {
      this.sum += n;
      this.min = Math.min(this.min, n);
      this.max = Math.max(this.max, n);
    }
    this.labels.push(label);
  }

  get out(): OutCell {
    // Количество — просто число: формат даты или денег ему не нужен.
    if (this.how === 'count') return { v: this.count };
    if (!this.first) return EMPTY;
    if (this.count === 1) return this.first;
    // Есть хотя бы один текст — сумма не имеет смысла, перечисляем всё.
    if (this.hasText || this.how === 'list') return text([...new Set(this.labels)].join(', '), this.first.style);
    // Двоичные дроби: 0,1 + 0,2 не должно показать 0,30000000000000004.
    const n = this.how === 'avg' ? this.sum / this.count : this.how === 'max' ? this.max : this.how === 'min' ? this.min : this.sum;
    return { v: Number(n.toFixed(10)), style: this.first.style };
  }
}

export const rowsToColumns = defineOp({
  name: 'rowsToColumns',
  title: t('op.rowsToColumns.title'),
  description: t('op.rowsToColumns.desc'),
  schema: z.object({
    sheet: zSheet,
    rows: z.array(zColumn).min(1).describe(t('schema.pivotRows')),
    column: zColumn.describe(t('schema.pivotColumn')),
    values: zColumn.describe(t('schema.pivotValues')),
    how: zHow,
    to: zResultSheet,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    needHeader(wb, sheet);
    const list = columnsIn(wb, sheet, [...p.rows, p.column, p.values]);
    if (list.length !== p.rows.length + 2) throw new OpError('pivotSameColumn');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const ids = columnsIn(wb, sheet, p.rows);
    const col = wb.resolveColumn(sheet, p.column);
    const val = wb.resolveColumn(sheet, p.values);
    const { rows } = wb.size(sheet);
    const heads = new Map<string, OutCell>();
    const lines = new Map<string, { id: OutCell[]; cells: Map<string, Cellful> }>();
    let joined = 0;
    for (let r = 1; r < rows; r++) {
      const id = ids.map((c) => normKey(shown(wb, sheet, r, c)));
      const h = shown(wb, sheet, r, col);
      if (!h || id.every((x) => !x)) continue; // без товара или без названия столбца класть некуда
      const hk = normKey(h);
      if (!heads.has(hk)) heads.set(hk, text(h, wb.meta.get(sheet)!.cells.get(cellKey(0, val))?.style));
      const lk = id.join('\u0001');
      const line = lines.get(lk) ?? { id: ids.map((c) => outCell(wb, sheet, r, c)), cells: new Map<string, Cellful>() };
      lines.set(lk, line);
      const cell = line.cells.get(hk) ?? new Cellful(p.how);
      line.cells.set(hk, cell);
      cell.add(wb.value(sheet, r, val), outCell(wb, sheet, r, val), shown(wb, sheet, r, val));
      if (cell.count === 2) joined++;
    }
    if (heads.size === 0) throw new OpError('pivotEmpty', { col: wb.colLabel(sheet, col) });
    if (heads.size > MAX_NEW_COLUMNS) throw new OpError('tooManyParts', { n: heads.size, max: MAX_NEW_COLUMNS });
    const order = [...heads.keys()];
    const grid: OutCell[][] = [
      [...ids.map((c) => outCell(wb, sheet, 0, c)), ...order.map((k) => heads.get(k)!)],
      ...[...lines.values()].map((l) => [...l.id, ...order.map((k) => l.cells.get(k)?.out ?? EMPTY)]),
    ];
    const widths = wb.meta.get(sheet)!.colWidths;
    const name = writeSheet(wb, p.to ?? t('op.rowsToColumns.sheet'), grid, ids.map((c) => widths.get(c)));
    const notes = joined > 0 ? [t(p.how === 'sum' ? 'note.pivotJoined' : 'note.pivotJoinedHow', { n: joined, how: t(`how.${p.how}`) })] : [];
    return {
      description: t('op.rowsToColumns.done', { col: wb.colLabel(sheet, col), values: wb.colLabel(sheet, val), rows: lines.size, cols: heads.size, sheet: name }),
      overwritten: 0,
      notes,
    };
  },
});

// ───────────────────────── одинаковые строки в одну ─────────────────────────

export const combineRows = defineOp({
  name: 'combineRows',
  title: t('op.combineRows.title'),
  description: t('op.combineRows.desc'),
  schema: z.object({
    sheet: zSheet,
    key: z.array(zColumn).min(1).describe(t('schema.combineKey')),
    sum: z.array(zColumn).min(1).describe(t('schema.combineSum')),
    how: zHow,
    to: zResultSheet,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    needHeader(wb, sheet);
    const key = columnsIn(wb, sheet, p.key);
    if (columnsIn(wb, sheet, p.sum).some((c) => key.includes(c))) throw new OpError('pivotSameColumn');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const key = columnsIn(wb, sheet, p.key);
    const sum = new Set(columnsIn(wb, sheet, p.sum));
    const cols = allColumns(wb, sheet);
    const { rows } = wb.size(sheet);
    const groups = new Map<string, { cells: OutCell[]; totals: Map<number, Cellful> }>();
    let total = 0;
    let differs = 0;
    for (let r = 1; r < rows; r++) {
      const parts = key.map((c) => normKey(shown(wb, sheet, r, c)));
      const cells = cols.map((c) => outCell(wb, sheet, r, c));
      if (cells.every((c) => c.v === null)) continue;
      total++;
      // Строка без ключа ни с чем не складывается — остаётся сама собой.
      const k = parts.every((x) => !x) ? `\u0002${r}` : parts.join('\u0001');
      let g = groups.get(k);
      if (!g) groups.set(k, (g = { cells, totals: new Map([...sum].map((c) => [c, new Cellful(p.how)])) }));
      else
        cols.forEach((c, i) => {
          if (sum.has(c) || key.includes(c)) return;
          if (g!.cells[i].v === null) g!.cells[i] = cells[i];
          else if (cells[i].v !== null && cells[i].v !== g!.cells[i].v) differs++;
        });
      for (const c of sum) g.totals.get(c)!.add(wb.value(sheet, r, c), cells[c], shown(wb, sheet, r, c));
    }
    const grid: OutCell[][] = [cols.map((c) => outCell(wb, sheet, 0, c))];
    for (const g of groups.values()) grid.push(cols.map((c, i) => (sum.has(c) ? g.totals.get(c)!.out : g.cells[i])));
    const names = (l: Iterable<number>) => [...l].map((c) => wb.colLabel(sheet, c)).join(', ');
    if (groups.size === total) return { description: t('op.combineRows.none', { key: names(key) }), overwritten: 0, notes: [] };
    const widths = wb.meta.get(sheet)!.colWidths;
    const name = writeSheet(wb, p.to ?? t('op.combineRows.sheet'), grid, cols.map((c) => widths.get(c)));
    const notes = differs > 0 ? [t('note.combineDiffers', { n: differs })] : [];
    if (hasFormulas(wb, sheet, cols)) notes.push(t('note.valuesOnly'));
    return { description: t('op.combineRows.done', { how: t(`how.${p.how}`), key: names(key), sum: names(sum), from: total, rows: groups.size, sheet: name }), overwritten: 0, notes };
  },
});
