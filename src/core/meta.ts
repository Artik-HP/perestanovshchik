// Всё, что не является значением или формулой: оформление, объединения, размеры и т. д.
// HyperFormula хранит содержимое, а SheetMeta — всё остальное; операции двигают их синхронно.
import { cellKey, parseKey, type Rect } from './address';

export interface CellMeta {
  /** Стиль в формате ExcelJS (font, fill, border, numFmt, alignment, protection). */
  style?: Record<string, unknown>;
  note?: string;
  link?: string;
  /** Проверка данных (выпадающий список) в формате ExcelJS — переезжает вместе с ячейкой. */
  validation?: Record<string, unknown>;
}

export interface RectItem<T = unknown> {
  rect: Rect;
  data: T;
}

export interface SheetMeta {
  name: string;
  cells: Map<string, CellMeta>;
  colWidths: Map<number, number>;
  rowHeights: Map<number, number>;
  hiddenRows?: Set<number>;
  merges: Rect[];
  validations: RectItem[];
  condFormats: RectItem[];
  autoFilter?: Rect;
  frozen?: { rows: number; cols: number };
}

export function emptyMeta(name: string): SheetMeta {
  return {
    name,
    cells: new Map(),
    colWidths: new Map(),
    rowHeights: new Map(),
    merges: [],
    validations: [],
    condFormats: [],
  };
}

export function cloneMeta(m: SheetMeta): SheetMeta {
  return structuredClone(m);
}

export type Axis = 'row' | 'col';

/** Отображение отрезка [a, b] по оси; null — если от отрезка ничего не осталось. */
function mapSpan(a: number, b: number, f: (i: number) => number | null): [number, number] | null {
  let min = Infinity;
  let max = -Infinity;
  let count = 0;
  for (let i = a; i <= b; i++) {
    const j = f(i);
    if (j === null) continue;
    count++;
    if (j < min) min = j;
    if (j > max) max = j;
  }
  if (count === 0) return null;
  // Если отрезок «рассыпался» (стал несплошным), оставляем его как был — так делает Excel
  // для проверки данных и условного форматирования при сортировке.
  if (max - min + 1 !== count) return [a, b];
  return [min, max];
}

function mapRect(r: Rect, axis: Axis, f: (i: number) => number | null): Rect | null {
  if (axis === 'row') {
    const s = mapSpan(r.r1, r.r2, f);
    return s && { ...r, r1: s[0], r2: s[1] };
  }
  const s = mapSpan(r.c1, r.c2, f);
  return s && { ...r, c1: s[0], c2: s[1] };
}

/**
 * Переставляет метаданные вдоль оси. f(старый индекс) → новый индекс или null (строка удалена
 * из листа, потому что переехала на другой лист).
 */
export function remapAxis(m: SheetMeta, axis: Axis, f: (i: number) => number | null): void {
  const cells = new Map<string, CellMeta>();
  for (const [k, v] of m.cells) {
    const [r, c] = parseKey(k);
    if (axis === 'row') {
      const nr = f(r);
      if (nr !== null) cells.set(cellKey(nr, c), v);
    } else {
      const nc = f(c);
      if (nc !== null) cells.set(cellKey(r, nc), v);
    }
  }
  m.cells = cells;

  if (axis === 'row' && m.hiddenRows) m.hiddenRows = new Set([...m.hiddenRows].map(f).filter((n): n is number => n !== null));
  const sizes = axis === 'row' ? m.rowHeights : m.colWidths;
  const nextSizes = new Map<number, number>();
  for (const [i, v] of sizes) {
    const j = f(i);
    if (j !== null) nextSizes.set(j, v);
  }
  if (axis === 'row') m.rowHeights = nextSizes;
  else m.colWidths = nextSizes;

  m.merges = m.merges.map((r) => mapRect(r, axis, f)).filter((r): r is Rect => r !== null);
  const mapItems = (items: RectItem[]) =>
    items
      .map((it) => ({ ...it, rect: mapRect(it.rect, axis, f) }))
      .filter((it): it is RectItem => it.rect !== null);
  m.validations = mapItems(m.validations);
  m.condFormats = mapItems(m.condFormats);
  if (m.autoFilter) m.autoFilter = mapRect(m.autoFilter, axis, f) ?? undefined;
}

/** Объединённые ячейки, которые пересекают отрезок оси частично. */
export function mergesCutBy(m: SheetMeta, axis: Axis, selected: Set<number>): Rect[] {
  return m.merges.filter((r) => {
    const [a, b] = axis === 'row' ? [r.r1, r.r2] : [r.c1, r.c2];
    let inSel = 0;
    for (let i = a; i <= b; i++) if (selected.has(i)) inSel++;
    return inSel > 0 && inSel < b - a + 1;
  });
}
