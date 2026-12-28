// Общие кусочки операций: схемы параметров и перенос блоков строк/столбцов через HyperFormula.
import { z } from 'zod';
import { parseSheetRange, rectToA1, type Rect } from '../address';
import { moveRowsInBulk, removeRowsInBulk, type RowMove } from '../bulk-rows';
import { OpError } from '../errors';
import { t } from '../i18n';
import { mergesCutBy, remapAxis, type Axis } from '../meta';
import type { Workbook } from '../workbook';
import type { MergePolicy } from './types';

export const zSheet = z.string().min(1).optional().describe(t('schema.sheet'));
export const zColumn = z.string().min(1).describe(t('schema.column'));
export const zRange = z.string().min(1).describe(t('schema.range'));
export const zCell = z.string().min(1).describe(t('schema.cell'));

export function parseRangeArg(wb: Workbook, text: string, defaultSheet?: string): { sheet: number; rect: Rect } {
  const p = parseSheetRange(text);
  if (!p) throw new OpError('badRange', { text });
  return { sheet: wb.sheetId(p.sheet ?? defaultSheet), rect: p.rect };
}

export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

export function checkInSheet(rect: Rect): void {
  if (rect.r2 >= MAX_ROWS || rect.c2 >= MAX_COLS) throw new OpError('rangeOutOfSheet', { range: rectToA1(rect) });
}

/** «5–10, 12» из индексов с нуля. */
export function rowsLabel(rows: number[]): string {
  const parts: string[] = [];
  let i = 0;
  while (i < rows.length) {
    let j = i;
    while (j + 1 < rows.length && rows[j + 1] === rows[j] + 1) j++;
    parts.push(i === j ? `${rows[i] + 1}` : `${rows[i] + 1}–${rows[j] + 1}`);
    i = j + 1;
  }
  return parts.join(', ');
}

/**
 * Учитывает объединённые ячейки, которые разрезает выделение.
 * 'expand' — добавить к выделению всю объединённую ячейку; 'unmerge' — разъединить; 'ask' — ошибка с вариантами.
 */
export function resolveMerges(
  wb: Workbook,
  sheet: number,
  axis: Axis,
  selected: Set<number>,
  policy: MergePolicy,
  notes: string[],
): void {
  for (;;) {
    const cut = mergesCutBy(wb.meta.get(sheet)!, axis, selected);
    if (cut.length === 0) return;
    const r = cut[0];
    const range = rectToA1(r);
    if (policy === 'ask') {
      throw new OpError('mergeSplit', { range }, [
        { label: t('merge.option.unmerge'), value: 'unmerge' },
        { label: t('merge.option.expand'), value: 'expand' },
        { label: t('merge.option.cancel'), value: 'cancel' },
      ]);
    }
    if (policy === 'unmerge') {
      const m = wb.metaW(sheet);
      m.merges = m.merges.filter((x) => x !== r);
      notes.push(t('report.mergeUnmerged', { range }));
    } else {
      const [a, b] = axis === 'row' ? [r.r1, r.r2] : [r.c1, r.c2];
      for (let i = a; i <= b; i++) selected.add(i);
      notes.push(t('report.mergeExpanded', { range }));
    }
  }
}

/** С какого числа отдельных кусков строки выгоднее записать заново одним куском (bulk-rows.ts), чем двигать по одному. */
const MANY_BLOCKS = 16;

/** Есть ли в книге хоть одна формула. Без них строки удаляются быстро и по одной. */
const anyFormula = (wb: Workbook) => wb.order.some((id) => wb.hf.getSheetFormulas(id).some((row) => row?.some(Boolean)));

/**
 * Перемещает выбранные строки/столбцы (возможно, несмежные) так, чтобы они встали подряд
 * перед элементом с исходным индексом insertBefore (или в конец). Исходный порядок сохраняется.
 * Ссылки в формулах корректирует HyperFormula, оформление — remapAxis.
 */
export function moveAxisBlocks(wb: Workbook, sheet: number, axis: Axis, selected: number[], insertBefore: number): void {
  const { rows, cols } = wb.size(sheet);
  // HF принимает цель не дальше конца данных; «за концом» = «в конец».
  const size = axis === 'row' ? rows : cols;
  insertBefore = Math.min(insertBefore, size);
  const sel = new Set(selected);
  let anchor = -1;
  for (let i = insertBefore; i < size; i++) {
    if (!sel.has(i)) {
      anchor = i;
      break;
    }
  }
  // Объединённая ячейка поперёк места вставки: вставляем перед её началом.
  if (anchor !== -1) {
    for (const r of wb.meta.get(sheet)!.merges) {
      const [a, b] = axis === 'row' ? [r.r1, r.r2] : [r.c1, r.c2];
      if (anchor > a && anchor <= b && !sel.has(a)) anchor = a;
    }
  }

  const blocks: number[][] = [];
  for (const i of selected) {
    const last = blocks.at(-1);
    if (last && last.at(-1)! + 1 === i) last.push(i);
    else blocks.push([i]);
  }

  /** Куски переносятся по одному; возвращает итоговый порядок: место → прежний номер. */
  const walk = (move: (start: number, n: number, target: number) => void): number[] => {
    const cur = Array.from({ length: size }, (_, i) => i);
    for (const block of blocks) {
      const start = cur.indexOf(block[0]);
      const n = block.length;
      const target = anchor === -1 ? cur.length : cur.indexOf(anchor);
      if (target === start + n) continue; // уже на месте
      move(start, n, target);
      // Excel позволяет выделить больше строк, чем JavaScript принимает аргументов функции.
      const place = target > start ? target - n : target;
      if (target < start) cur.copyWithin(target + n, target, start);
      else cur.copyWithin(start, start + n, target);
      for (let i = 0; i < n; i++) cur[place + i] = block[i];
    }
    return cur;
  };

  const hf = wb.hf;
  let cur: number[] | undefined;
  if (axis === 'row' && blocks.length > MANY_BLOCKS) {
    const at = anchor === -1 ? size : anchor;
    const next: number[] = [];
    for (let i = 0; i < at; i++) if (!sel.has(i)) next.push(i);
    for (const block of blocks) for (const i of block) next.push(i);
    for (let i = at; i < size; i++) if (!sel.has(i)) next.push(i);
    const moves = () => {
      const list: RowMove[] = [];
      if (blocks.some((b, k) => k > 0 && b[0] < blocks[k - 1][0])) {
        walk((...m) => list.push(m));
        return list;
      }
      // Куски идут сверху вниз, поэтому место каждого известно без проигрывания всех переносов по очереди.
      let above = 0; // уже перенесено строк, стоявших выше места вставки
      let below = 0; // и ниже него
      for (const block of blocks) {
        const n = block.length;
        const up = block[0] >= at;
        const start = up ? block[0] : block[0] - above;
        const target = at + below;
        if (target !== start + n) list.push([start, n, target]);
        if (up) below += n;
        else above += n;
      }
      return list;
    };
    if (moveRowsInBulk(wb, sheet, next, moves)) cur = next;
  }
  if (!cur)
    wb.mutate(() => {
      cur = walk((start, n, target) => (axis === 'row' ? hf.moveRows(sheet, start, n, target) : hf.moveColumns(sheet, start, n, target)));
    });

  const newPos = new Array<number>(size);
  cur!.forEach((orig, pos) => (newPos[orig] = pos));
  remapAxis(wb.metaW(sheet), axis, (i) => (i < size ? newPos[i] : i));
}

/** Произвольная перестановка столбцов (want[pos] = исходный индекс) серией одиночных переносов. */
export function permuteColumns(wb: Workbook, sheet: number, want: number[]): void {
  const cur = want.map((_, i) => i);
  wb.mutate(() => {
    for (let pos = 0; pos < want.length; pos++) {
      if (cur[pos] === want[pos]) continue;
      const from = cur.indexOf(want[pos]);
      wb.hf.moveColumns(sheet, from, 1, pos);
      const [x] = cur.splice(from, 1);
      cur.splice(pos, 0, x);
    }
  });
  const newPos = new Array<number>(want.length);
  want.forEach((orig, pos) => (newPos[orig] = pos));
  remapAxis(wb.metaW(sheet), 'col', (i) => (i < want.length ? newPos[i] : i));
}

/**
 * Убирает строки или столбцы из листа (данные уже перенесены в другое место — на другой лист
 * или в другой файл). Метаданные сдвигаются следом.
 */
export function removeAxisItems(wb: Workbook, sheet: number, axis: Axis, items: number[]): void {
  const sorted = [...new Set(items)].sort((a, b) => a - b);
  if (sorted.length === 0) return;
  // Блоки [начало, количество] снизу вверх: так индексы верхних блоков не сдвигаются.
  const blocks: [number, number][] = [];
  for (let k = sorted.length - 1; k >= 0; k--) {
    const last = blocks.at(-1);
    if (last && last[0] - 1 === sorted[k]) {
      last[0] = sorted[k];
      last[1]++;
    } else blocks.push([sorted[k], 1]);
  }
  const many = axis === 'row' && blocks.length > MANY_BLOCKS;
  if (!many || !anyFormula(wb) || !removeRowsInBulk(wb, sheet, sorted, (r) => countBelow(sorted, r))) wb.mutate(() => {
    for (let i = 0; i < blocks.length; i += 4096) {
      const chunk = blocks.slice(i, i + 4096);
      if (axis === 'row') wb.hf.removeRows(sheet, ...chunk);
      else wb.hf.removeColumns(sheet, ...chunk);
    }
  });
  const removed = new Set(sorted);
  remapAxis(wb.metaW(sheet), axis, (i) => (removed.has(i) ? null : i - countBelow(sorted, i)));
}

/** Сколько чисел отсортированного массива меньше x (двоичный поиск). */
function countBelow(sorted: number[], x: number): number {
  let lo = 0;
  let hi = sorted.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (sorted[mid] < x) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}
