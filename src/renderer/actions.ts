// Выделение и перевод действий пользователя (мышь, клавиатура, меню) в вызовы операций каталога.
// Здесь нет DOM — модуль покрыт тестами.
import { colToLetters, parseSheetRange, quoteSheet, rectToA1, type Rect } from '../core/address';
import { t } from '../core/i18n';
import type { OpCallDTO } from '../service/types';

export const MAX_ROW = 1_048_575;
export const MAX_COL = 16_383;

export interface Cell {
  row: number;
  col: number;
}

export interface Sel {
  kind: 'cells' | 'rows' | 'cols';
  ranges: Rect[];
  active: Cell;
  anchor: Cell;
}

export interface Mods {
  shift: boolean;
  ctrl: boolean;
  alt: boolean;
}

export type Drop =
  | { kind: 'cols'; cols: number[]; before: number; mods: Mods }
  | { kind: 'rows'; rows: number[]; before: number; mods: Mods }
  | { kind: 'range'; rect: Rect; to: Cell; mods: Mods };

export interface Planned {
  label: string;
  calls: OpCallDTO[];
  /** Выделение после выполнения — на перемещённом блоке. */
  sel?: Sel;
}

export const cellSel = (row: number, col: number): Sel => ({
  kind: 'cells',
  ranges: [{ r1: row, c1: col, r2: row, c2: col }],
  active: { row, col },
  anchor: { row, col },
});

export function colsSel(cols: number[]): Sel {
  const ranges = blocks(cols).map(([a, b]) => ({ r1: 0, c1: a, r2: MAX_ROW, c2: b }));
  return { kind: 'cols', ranges, active: { row: 0, col: cols[0] }, anchor: { row: 0, col: cols[0] } };
}

export function rowsSel(rows: number[]): Sel {
  const ranges = blocks(rows).map(([a, b]) => ({ r1: a, c1: 0, r2: b, c2: MAX_COL }));
  return { kind: 'rows', ranges, active: { row: rows[0], col: 0 }, anchor: { row: rows[0], col: 0 } };
}

export function rangeSel(rect: Rect): Sel {
  return { kind: 'cells', ranges: [rect], active: { row: rect.r1, col: rect.c1 }, anchor: { row: rect.r1, col: rect.c1 } };
}

/** Непрерывные отрезки отсортированного списка индексов. */
export function blocks(idx: number[]): [number, number][] {
  const s = [...new Set(idx)].sort((a, b) => a - b);
  const out: [number, number][] = [];
  for (const i of s) {
    const last = out.at(-1);
    if (last && last[1] + 1 === i) last[1] = i;
    else out.push([i, i]);
  }
  return out;
}

/** Строки выделения (с нуля), ограниченные размером данных. */
export function selRows(sel: Sel, limit: number): number[] {
  const out = new Set<number>();
  for (const r of sel.ranges) for (let i = r.r1; i <= Math.min(r.r2, limit - 1); i++) out.add(i);
  return [...out].sort((a, b) => a - b);
}

export function selCols(sel: Sel, limit: number): number[] {
  const out = new Set<number>();
  for (const r of sel.ranges) for (let i = r.c1; i <= Math.min(r.c2, limit - 1); i++) out.add(i);
  return [...out].sort((a, b) => a - b);
}

const L = (c: number) => `#${colToLetters(c)}`;
const rowsLabel = (rows: number[]) => blocks(rows).map(([a, b]) => (a === b ? `${a + 1}` : `${a + 1}–${b + 1}`)).join(', ');
const colsLabel = (cols: number[]) =>
  blocks(cols).map(([a, b]) => (a === b ? colToLetters(a) : `${colToLetters(a)}–${colToLetters(b)}`)).join(', ');
const rowSpecs = (rows: number[]) => blocks(rows).map(([a, b]) => (a === b ? a + 1 : { from: a + 1, to: b + 1 }));

export function rangeRef(sheetName: string, rect: Rect): string {
  return `${quoteSheet(sheetName)}!${rectToA1(rect)}`;
}

/**
 * Сдвиг выделенных строк на одну позицию (Alt+Shift+↑/↓) или в начало/конец.
 * firstRow — первая строка данных (1, если есть заголовок): выше неё по Alt+Shift+↑ не поднимаемся.
 */
export function planRows(rows: number[], dir: 'up' | 'down' | 'start' | 'end', dataRows: number, firstRow: number): Planned | null {
  if (rows.length === 0) return null;
  const min = rows[0];
  const max = rows.at(-1)!;
  const n = rows.length;
  let target: unknown;
  let newStart: number;
  if (dir === 'up') {
    if (min <= 0) return null;
    target = { before: min };
    newStart = min - 1;
  } else if (dir === 'down') {
    if (max >= dataRows - 1) return null;
    target = { after: max + 2 };
    newStart = max + 2 - n;
  } else if (dir === 'start') {
    target = 'start';
    newStart = firstRow;
  } else {
    target = 'end';
    newStart = dataRows - n;
  }
  const label = t(n === 1 ? 'action.moveRow' : 'action.moveRows', { rows: rowsLabel(rows), where: t(`dir.${dir}`) });
  return {
    label,
    calls: [{ op: 'moveRows', params: { rows: rowSpecs(rows), target } }],
    sel: rowsSel(Array.from({ length: n }, (_, i) => newStart + i)),
  };
}

export function planCols(cols: number[], dir: 'left' | 'right' | 'start' | 'end', dataCols: number): Planned | null {
  if (cols.length === 0) return null;
  const min = cols[0];
  const max = cols.at(-1)!;
  const n = cols.length;
  let target: unknown;
  let newStart: number;
  if (dir === 'left') {
    if (min <= 0) return null;
    target = { before: L(min - 1) };
    newStart = min - 1;
  } else if (dir === 'right') {
    if (max >= dataCols - 1) return null;
    target = { after: L(max + 1) };
    newStart = max + 2 - n;
  } else if (dir === 'start') {
    target = 'start';
    newStart = 0;
  } else {
    target = 'end';
    newStart = dataCols - n;
  }
  const label = t(n === 1 ? 'action.moveCol' : 'action.moveCols', { cols: colsLabel(cols), where: t(`dir.${dir}`) });
  return {
    label,
    calls: [{ op: 'moveColumns', params: { columns: cols.map(L), target } }],
    sel: colsSel(Array.from({ length: n }, (_, i) => newStart + i)),
  };
}

/** Перетаскивание мышью → операция. Режимы: Shift — со сдвигом, Ctrl — копия, Alt — обмен. */
export function planDrop(d: Drop, sheetName: string, dataRows: number, dataCols: number): Planned | null {
  if (d.kind === 'cols') {
    const n = d.cols.length;
    if (d.mods.ctrl || d.mods.alt) {
      // Копия или обмен целых столбцов — как диапазонов высотой в данные.
      const h = Math.max(dataRows, 1) - 1;
      const [a, b] = [d.cols[0], d.cols.at(-1)!];
      if (b - a + 1 !== n) return null; // для копии и обмена — только смежные столбцы
      const src = { r1: 0, c1: a, r2: h, c2: b };
      if (d.mods.alt) {
        const dst = { r1: 0, c1: d.before, r2: h, c2: d.before + n - 1 };
        return {
          label: t('action.swap', { a: rectToA1(src), b: rectToA1(dst) }),
          calls: [{ op: 'swapRanges', params: { a: rangeRef(sheetName, src), b: rangeRef(sheetName, dst) } }],
          sel: colsSel(range(d.before, n)),
        };
      }
      return {
        label: t('action.copy', { from: colsLabel(d.cols), to: colToLetters(d.before) }),
        calls: [{ op: 'copyRange', params: { from: rangeRef(sheetName, src), to: `${colToLetters(d.before)}1` } }],
        sel: colsSel(range(d.before, n)),
      };
    }
    if (d.cols.includes(d.before) || (blocks(d.cols).length === 1 && d.before === d.cols.at(-1)! + 1)) return null;
    const target = d.before >= dataCols ? 'end' : { before: L(d.before) };
    const before = d.cols.filter((c) => c < d.before).length;
    const start = Math.min(d.before, dataCols) - before;
    return {
      label: t(n === 1 ? 'action.moveCol' : 'action.moveCols', {
        cols: colsLabel(d.cols),
        where: d.before >= dataCols ? t('dir.end') : t('where.before', { target: colToLetters(d.before) }),
      }),
      calls: [{ op: 'moveColumns', params: { columns: d.cols.map(L), target } }],
      sel: colsSel(range(start, n)),
    };
  }
  if (d.kind === 'rows') {
    const n = d.rows.length;
    if (d.mods.ctrl || d.mods.alt) {
      const w = Math.max(dataCols, 1) - 1;
      const [a, b] = [d.rows[0], d.rows.at(-1)!];
      if (b - a + 1 !== n) return null;
      const src = { r1: a, c1: 0, r2: b, c2: w };
      if (d.mods.alt) {
        const dst = { r1: d.before, c1: 0, r2: d.before + n - 1, c2: w };
        return {
          label: t('action.swap', { a: rectToA1(src), b: rectToA1(dst) }),
          calls: [{ op: 'swapRanges', params: { a: rangeRef(sheetName, src), b: rangeRef(sheetName, dst) } }],
          sel: rowsSel(range(d.before, n)),
        };
      }
      return {
        label: t('action.copy', { from: rowsLabel(d.rows), to: String(d.before + 1) }),
        calls: [{ op: 'copyRange', params: { from: rangeRef(sheetName, src), to: `A${d.before + 1}` } }],
        sel: rowsSel(range(d.before, n)),
      };
    }
    if (d.rows.includes(d.before) || (blocks(d.rows).length === 1 && d.before === d.rows.at(-1)! + 1)) return null;
    const target = d.before >= dataRows ? 'end' : { before: d.before + 1 };
    const above = d.rows.filter((r) => r < d.before).length;
    const start = Math.min(d.before, dataRows) - above;
    return {
      label: t(n === 1 ? 'action.moveRow' : 'action.moveRows', {
        rows: rowsLabel(d.rows),
        where: d.before >= dataRows ? t('dir.end') : t('where.before', { target: String(d.before + 1) }),
      }),
      calls: [{ op: 'moveRows', params: { rows: rowSpecs(d.rows), target } }],
      sel: rowsSel(range(start, n)),
    };
  }
  const { rect, to } = d;
  if (to.row === rect.r1 && to.col === rect.c1) return null;
  const h = rect.r2 - rect.r1;
  const w = rect.c2 - rect.c1;
  const dst = { r1: to.row, c1: to.col, r2: to.row + h, c2: to.col + w };
  const from = rangeRef(sheetName, rect);
  const toRef = `${quoteSheet(sheetName)}!${colToLetters(to.col)}${to.row + 1}`;
  if (d.mods.alt) {
    return {
      label: t('action.swap', { a: rectToA1(rect), b: rectToA1(dst) }),
      calls: [{ op: 'swapRanges', params: { a: from, b: rangeRef(sheetName, dst) } }],
      sel: rangeSel(dst),
    };
  }
  if (d.mods.ctrl) {
    return {
      label: t('action.copy', { from: rectToA1(rect), to: rectToA1(dst) }),
      calls: [{ op: 'copyRange', params: { from, to: toRef } }],
      sel: rangeSel(dst),
    };
  }
  if (d.mods.shift) return planShiftInsert(sheetName, rect, to);
  return {
    label: t('action.move', { from: rectToA1(rect), to: rectToA1(dst) }),
    calls: [{ op: 'moveRange', params: { from, to: toRef } }],
    sel: rangeSel(dst),
  };
}

/** Вставка со сдвигом: вниз, если блок двигается по вертикали, иначе вправо. */
export function planShiftInsert(sheetName: string, rect: Rect, to: Cell): Planned {
  const vertical = to.col === rect.c1 || Math.abs(to.row - rect.r1) >= Math.abs(to.col - rect.c1);
  const mode = vertical ? 'shiftDown' : 'shiftRight';
  const h = rect.r2 - rect.r1;
  const w = rect.c2 - rect.c1;
  // Если блок уходит вниз (вправо) по тем же столбцам (строкам), после изъятия место сдвигается.
  let r = to.row;
  let c = to.col;
  if (vertical && to.row > rect.r2 && to.col <= rect.c2 && to.col + w >= rect.c1) r -= h + 1;
  if (!vertical && to.col > rect.c2 && to.row <= rect.r2 && to.row + h >= rect.r1) c -= w + 1;
  const dst = { r1: r, c1: c, r2: r + h, c2: c + w };
  return {
    label: t('action.moveShift', { from: rectToA1(rect), to: rectToA1(dst) }),
    calls: [
      {
        op: 'moveRange',
        params: { from: rangeRef(sheetName, rect), to: `${quoteSheet(sheetName)}!${colToLetters(to.col)}${to.row + 1}`, mode },
      },
    ],
    sel: rangeSel(dst),
  };
}

/** Ctrl+V после Ctrl+X или Ctrl+C. */
export function planPaste(
  mark: { sheetName: string; sel: Sel; mode: 'cut' | 'copy' },
  targetSheet: string,
  at: Cell,
  shift: boolean,
  dataRows: number,
  dataCols: number,
): Planned | null {
  const { sel } = mark;
  const sameSheet = mark.sheetName === targetSheet;
  if (mark.mode === 'cut' && sameSheet && sel.kind === 'cols') {
    return planDrop({ kind: 'cols', cols: selCols(sel, MAX_COL + 1), before: at.col, mods: none }, targetSheet, dataRows, dataCols);
  }
  if (mark.mode === 'cut' && sameSheet && sel.kind === 'rows') {
    return planDrop({ kind: 'rows', rows: selRows(sel, MAX_ROW + 1), before: at.row, mods: none }, targetSheet, dataRows, dataCols);
  }
  const src = clampRect(sel.ranges[0], dataRows, dataCols);
  const h = src.r2 - src.r1;
  const w = src.c2 - src.c1;
  const dst = { r1: at.row, c1: at.col, r2: at.row + h, c2: at.col + w };
  const from = rangeRef(mark.sheetName, src);
  const to = `${quoteSheet(targetSheet)}!${colToLetters(at.col)}${at.row + 1}`;
  if (mark.mode === 'copy') {
    return {
      label: t('action.copy', { from: rectToA1(src), to: rectToA1(dst) }),
      calls: [{ op: 'copyRange', params: { from, to } }],
      sel: rangeSel(dst),
    };
  }
  if (shift && sameSheet) return planShiftInsert(targetSheet, src, at);
  return {
    label: t('action.move', { from: rectToA1(src), to: rectToA1(dst) }),
    calls: [{ op: 'moveRange', params: { from, to, mode: shift ? 'shiftDown' : 'replace' } }],
    sel: rangeSel(dst),
  };
}

const none: Mods = { shift: false, ctrl: false, alt: false };
const range = (start: number, n: number) => Array.from({ length: n }, (_, i) => start + i);

export function clampRect(r: Rect, rows: number, cols: number): Rect {
  return { r1: r.r1, c1: r.c1, r2: Math.min(r.r2, Math.max(rows - 1, r.r1)), c2: Math.min(r.c2, Math.max(cols - 1, r.c1)) };
}

/** Русская форма слова по числу: 1 строка, 2 строки, 5 строк. */
export function plural(n: number, base: string): string {
  const m10 = n % 10;
  const m100 = n % 100;
  const form = m10 === 1 && m100 !== 11 ? 'one' : m10 >= 2 && m10 <= 4 && (m100 < 12 || m100 > 14) ? 'few' : 'many';
  return t(`${base}.${form}`);
}

/**
 * «B2:D20 → Лист2!F5» (также «->» и «=>»): откуда и куда для moveRange.
 * Без имени листа источник берётся с текущего листа, а место назначения — с листа источника.
 */
export function parseAddressMove(text: string, currentSheet: string): { from: string; to: string } | null {
  const m = /^\s*(.+?)\s*(?:→|->|=>)\s*(.+?)\s*$/.exec(text);
  if (!m) return null;
  const from = parseSheetRange(m[1]);
  const to = parseSheetRange(m[2]);
  if (!from || !to) return null;
  const cell = `${colToLetters(to.rect.c1)}${to.rect.r1 + 1}`;
  return {
    from: `${quoteSheet(from.sheet ?? currentSheet)}!${rectToA1(from.rect)}`,
    to: to.sheet ? `${quoteSheet(to.sheet)}!${cell}` : cell,
  };
}
