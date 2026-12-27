// Перенос и удаление множества разбросанных строк одним действием.
// HyperFormula двигает каждый кусок отдельно и каждый раз правит все формулы книги, а при отмене делает
// это снова: на 2000 строк с формулой в каждой Ctrl+Z занимал почти минуту. Здесь новый порядок строк и новые
// ссылки вычисляются сразу целиком, по тем же правилам, и записываются одним куском.
// Если в книге есть то, что по тексту формулы не переписать (имена, формулы массива, ссылки на целые
// строки и столбцы, ссылка на удаляемую ячейку), функции возвращают false — и работает обычный путь.
import type { RawCellContent } from 'hyperformula';
import { formatRef, rewriteRefs, shiftRelative } from './formula-refs';
import type { Workbook } from './workbook';

/** Перенос куска: откуда, сколько строк, перед какой строкой (в нумерации на момент переноса). */
export type RowMove = [start: number, count: number, target: number];

interface RowMap {
  cell: (row: number) => number | null;
  range: (r1: number, r2: number) => [number, number] | null;
  /** С этой строки лист физически укоротится: формулы со ссылками сюда записываются заново в любом случае. */
  cutFrom: number;
}

/** «A:A», «2:5» — такие ссылки rewriteRefs не разбирает. */
const WHOLE_AXIS_RE = /(^|[^\wА-Яа-яЁё$.])(\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![\wА-Яа-яЁё(])/; // i18n-ok: буквы имён листов
const key = (sheet: number, row: number, col: number) => `${sheet}:${row}:${col}`;

/** Формулы книги, которые изменятся: адрес → новый текст. null — переписать по тексту нельзя. */
function rewriteAll(wb: Workbook, sheet: number, map: RowMap): Map<string, { sheet: number; row: number; col: number; text: string }> | null {
  if (wb.hf.listNamedExpressions().length > 0) return null;
  const out = new Map<string, { sheet: number; row: number; col: number; text: string }>();
  const ids = new Map(wb.order.map((id) => [wb.sheetName(id).toLowerCase(), id]));
  for (const host of wb.order) {
    const formulas = wb.hf.getSheetFormulas(host);
    for (let row = 0; row < formulas.length; row++) {
      for (let col = 0; col < (formulas[row]?.length ?? 0); col++) {
        const f = formulas[row][col];
        if (!f) continue;
        if (WHOLE_AXIS_RE.test(f) || wb.hf.isCellPartOfArray({ sheet: host, row, col })) return null;
        let lost = false;
        let touched = false;
        const text = rewriteRefs(f, (ref) => {
          if ((ref.sheet === undefined ? host : ids.get(ref.sheet.toLowerCase())) !== sheet) return null;
          const { r1, r2 } = ref.rect;
          if (r2 >= map.cutFrom) touched = true;
          const one = ref.isRange ? null : map.cell(r1);
          const to = ref.isRange ? map.range(r1, r2) : one === null ? null : ([one, one] as const);
          if (!to) {
            lost = true;
            return null;
          }
          if (to[0] === r1 && to[1] === r2) return null;
          return formatRef({ ...ref, rect: { ...ref.rect, r1: to[0], r2: to[1] } }, ref.sheet);
        });
        if (lost) return null;
        if (touched || text !== f) out.set(key(host, row, col), { sheet: host, row, col, text });
      }
    }
  }
  return out;
}

/** Строки листа в новом порядке, с уже переписанными формулами. */
function rowsOf(wb: Workbook, sheet: number, order: number[], texts: Map<string, { text: string }>): RawCellContent[][] {
  const { cols } = wb.size(sheet);
  return order.map((r) => Array.from({ length: cols }, (_, c) => texts.get(key(sheet, r, c))?.text ?? wb.raw(sheet, r, c)));
}

/** Новый порядок строк: next[место] = прежний номер. moves — те же переносы по одному, для диапазонов в формулах. */
export function moveRowsInBulk(wb: Workbook, sheet: number, next: number[], moves: () => RowMove[]): boolean {
  const size = next.length;
  const place = new Array<number>(size);
  next.forEach((orig, pos) => (place[orig] = pos));
  let list: RowMove[] | undefined;
  const seen = new Map<string, [number, number]>();
  const range = (r1: number, r2: number): [number, number] => {
    const k = `${r1}:${r2}`;
    let hit = seen.get(k);
    if (!hit) seen.set(k, (hit = (list ??= moves()).reduce<[number, number]>(([a, b], m) => moveRange(a, b, m), [r1, r2])));
    return hit;
  };
  const texts = rewriteAll(wb, sheet, { cell: (r) => (r < size ? place[r] : r), range, cutFrom: Infinity });
  if (!texts) return false;
  let lo = 0;
  while (lo < size && next[lo] === lo) lo++;
  let hi = size - 1;
  while (hi > lo && next[hi] === hi) hi--;
  if (lo >= hi) return true;
  const grid = rowsOf(wb, sheet, next.slice(lo, hi + 1), texts);
  wb.mutate(() => {
    wb.hf.setCellContents({ sheet, row: lo, col: 0 }, grid);
    for (const x of texts.values()) if (x.sheet !== sheet || x.row < lo || x.row > hi) wb.hf.setCellContents({ sheet: x.sheet, row: x.row, col: x.col }, x.text);
  });
  return true;
}

/** Диапазон после переноса куска: раздвигается местом вставки, едет с куском, только если лежит в нём целиком. */
function moveRange(a: number, b: number, [start, n, target]: RowMove): [number, number] {
  if (a >= target) a += n;
  if (b >= target) b += n;
  const from = target < start ? start + n : start;
  const last = from + n - 1;
  if (a >= from && b <= last) {
    a += target - from;
    b += target - from;
  }
  if (a >= from && a <= last) a = last + 1;
  if (b >= from && b <= last) b = from - 1;
  return [a > last ? a - n : a, b > last ? b - n : b];
}

/**
 * Сортировка: newPos[прежний номер] = новый. Формула едет со строкой, как при копировании, — так же делает
 * setRowOrder библиотеки, но он на каждой строке копирует весь журнал отмены, и 50 000 строк занимали 19 секунд.
 */
export function sortRowsInBulk(wb: Workbook, sheet: number, newPos: number[]): boolean {
  const { cols } = wb.size(sheet);
  const next = new Array<number>(newPos.length);
  newPos.forEach((pos, orig) => (next[pos] = orig));
  let lo = 0;
  while (lo < next.length && next[lo] === lo) lo++;
  let hi = next.length - 1;
  while (hi > lo && next[hi] === hi) hi--;
  if (lo >= hi) return false;
  const grid: RawCellContent[][] = [];
  for (let to = lo; to <= hi; to++) {
    const row = next[to];
    const line: RawCellContent[] = [];
    for (let col = 0; col < cols; col++) {
      const f = wb.hf.getCellFormula({ sheet, row, col });
      if (f === undefined) line.push(wb.raw(sheet, row, col));
      else if (WHOLE_AXIS_RE.test(f) || wb.hf.isCellPartOfArray({ sheet, row, col })) return false;
      else line.push(shiftRelative(f, to - row, 0));
    }
    grid.push(line);
  }
  wb.mutate(() => wb.hf.setCellContents({ sheet, row: lo, col: 0 }, grid));
  return true;
}

/** Удаление строк removed (по возрастанию, без повторов). below(r) — сколько из них выше r. */
export function removeRowsInBulk(wb: Workbook, sheet: number, removed: number[], below: (row: number) => number): boolean {
  // Последние удаляемые строки уже могли опустеть и не считаться таблицей.
  const rows = Math.max(wb.size(sheet).rows, removed.at(-1)! + 1);
  const gone = new Set(removed);
  const range = (r1: number, r2: number): [number, number] | null => {
    const [a, b] = [r1 - below(r1), r2 - below(r2 + 1)];
    return a <= b ? [a, b] : null;
  };
  const cut = rows - removed.length;
  const texts = rewriteAll(wb, sheet, { cell: (r) => (gone.has(r) ? null : r - below(r)), range, cutFrom: cut });
  if (!texts) return false;
  const first = removed[0];
  const kept: number[] = [];
  for (let r = first; r < rows; r++) if (!gone.has(r)) kept.push(r);
  const grid = rowsOf(wb, sheet, kept, texts);
  wb.mutate(() => {
    // Сначала лист укорачивается, затем оставшиеся строки ложатся на свои места.
    wb.hf.removeRows(sheet, [cut, removed.length]);
    if (grid.length) wb.hf.setCellContents({ sheet, row: first, col: 0 }, grid);
    for (const x of texts.values()) if (x.sheet !== sheet || x.row < first) wb.hf.setCellContents({ sheet: x.sheet, row: x.row, col: x.col }, x.text);
  });
  return true;
}
