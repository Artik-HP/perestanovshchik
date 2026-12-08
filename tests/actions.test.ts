// Перевод действий мыши и клавиатуры в операции: план выполняется на настоящей книге,
// а выделение после действия должно стоять ровно на перемещённых данных.
import { describe, expect, it } from 'vitest';
import type { Rect } from '../src/core/address';
import type { OpCall } from '../src/core/history';
import {
  blocks,
  planCols,
  planDrop,
  planPaste,
  planRows,
  planShiftInsert,
  parseAddressMove,
  plural,
  rangeSel,
  colsSel,
  type Mods,
  type Planned,
} from '../src/renderer/actions';
import { book } from './helpers';

const ROWS = 7; // заголовок + 6 строк данных
const COLS = 5;
const none: Mods = { shift: false, ctrl: false, alt: false };
const ctrl: Mods = { ...none, ctrl: true };
const alt: Mods = { ...none, alt: true };
const shift: Mods = { ...none, shift: true };

function fresh() {
  const grid = Array.from({ length: ROWS }, (_, r) =>
    Array.from({ length: COLS }, (_, c) => (r === 0 ? `H${c}` : `r${r}c${c}`)),
  );
  return book({ Лист1: grid });
}

/** Значения прямоугольника (с нуля), обрезанного по данным. */
function grab(wb: ReturnType<typeof fresh>['wb'], r: Rect) {
  const out: unknown[][] = [];
  for (let i = r.r1; i <= Math.min(r.r2, ROWS - 1); i++) {
    const row: unknown[] = [];
    for (let j = r.c1; j <= Math.min(r.c2, COLS - 1); j++) row.push(wb.value(0, i, j));
    out.push(row);
  }
  return out;
}

/** Выполняет план; возвращает, что лежало в источнике до и что лежит в выделении после. */
function apply(p: Planned | null, src: Rect) {
  expect(p).not.toBeNull();
  const { wb, h } = fresh();
  const before = grab(wb, src);
  h.execute(p!.label, p!.calls as OpCall[]);
  const after = p!.sel!.ranges.flatMap((r) => grab(wb, r));
  return { before, after, wb };
}

const fullCols = (a: number, b: number): Rect => ({ r1: 0, c1: a, r2: ROWS - 1, c2: b });
const fullRows = (a: number, b: number): Rect => ({ r1: a, c1: 0, r2: b, c2: COLS - 1 });

describe('Сдвиг строк и столбцов клавиатурой', () => {
  it.each([
    ['up', [3, 4]],
    ['down', [2, 3]],
    ['start', [4, 5]],
    ['end', [1, 2]],
  ] as const)('строки %s: выделение следует за строками', (dir, rows) => {
    const { before, after } = apply(planRows([...rows], dir, ROWS, 1), fullRows(rows[0], rows[1]));
    expect(after).toEqual(before);
  });

  it('строку данных нельзя поднять выше первой строки и опустить ниже последней', () => {
    expect(planRows([0], 'up', ROWS, 1)).toBeNull();
    expect(planRows([ROWS - 1], 'down', ROWS, 1)).toBeNull();
  });

  it.each([
    ['left', [2]],
    ['right', [1, 2]],
    ['start', [3]],
    ['end', [0, 1]],
  ] as const)('столбцы %s: выделение следует за столбцами', (dir, cols) => {
    const { before, after } = apply(planCols([...cols], dir, COLS), fullCols(cols[0], cols.at(-1)!));
    expect(after).toEqual(before);
  });
});

describe('Перетаскивание мышью', () => {
  it('столбцы B:C перед E — без затирания, порядок A D B C E', () => {
    const p = planDrop({ kind: 'cols', cols: [1, 2], before: 4, mods: none }, 'Лист1', ROWS, COLS);
    const { before, after, wb } = apply(p, fullCols(1, 2));
    expect(after).toEqual(before);
    expect([0, 1, 2, 3, 4].map((c) => wb.value(0, 0, c))).toEqual(['H0', 'H3', 'H1', 'H2', 'H4']);
  });

  it('столбец за последний — в конец', () => {
    const p = planDrop({ kind: 'cols', cols: [0], before: COLS, mods: none }, 'Лист1', ROWS, COLS);
    const { before, after } = apply(p, fullCols(0, 0));
    expect(after).toEqual(before);
  });

  it('несмежные строки 2 и 5 перед строкой 2 собираются вместе', () => {
    const p = planDrop({ kind: 'rows', rows: [1, 4], before: 6, mods: none }, 'Лист1', ROWS, COLS);
    const { after } = apply(p, fullRows(1, 1));
    expect(after.map((r) => r[0])).toEqual(['r1c0', 'r4c0']);
  });

  it('отпускание на месте ничего не делает', () => {
    expect(planDrop({ kind: 'cols', cols: [1], before: 1, mods: none }, 'Лист1', ROWS, COLS)).toBeNull();
    expect(planDrop({ kind: 'cols', cols: [1], before: 2, mods: none }, 'Лист1', ROWS, COLS)).toBeNull();
    const rect = { r1: 1, c1: 1, r2: 2, c2: 2 };
    expect(planDrop({ kind: 'range', rect, to: { row: 1, col: 1 }, mods: none }, 'Лист1', ROWS, COLS)).toBeNull();
  });

  it('Ctrl — копия столбца, источник не меняется', () => {
    const p = planDrop({ kind: 'cols', cols: [0], before: 3, mods: ctrl }, 'Лист1', ROWS, COLS);
    const { before, after, wb } = apply(p, fullCols(0, 0));
    expect(after).toEqual(before);
    expect(wb.value(0, 2, 0)).toBe('r2c0');
  });

  it('Alt — обмен строк местами', () => {
    const p = planDrop({ kind: 'rows', rows: [1, 2], before: 4, mods: alt }, 'Лист1', ROWS, COLS);
    const { before, after, wb } = apply(p, fullRows(1, 2));
    expect(after).toEqual(before);
    expect(wb.value(0, 1, 0)).toBe('r4c0');
  });

  it.each([
    ['перемещение', none, { row: 4, col: 3 }],
    ['копия', ctrl, { row: 4, col: 0 }],
    ['обмен', alt, { row: 4, col: 3 }],
    ['со сдвигом вниз', shift, { row: 5, col: 1 }],
    ['со сдвигом вправо', shift, { row: 1, col: 4 }],
  ] as const)('диапазон B2:C3 — %s: выделение на перенесённых данных', (_, mods, to) => {
    const rect = { r1: 1, c1: 1, r2: 2, c2: 2 };
    const { before, after } = apply(planDrop({ kind: 'range', rect, to: { ...to }, mods }, 'Лист1', ROWS, COLS), rect);
    expect(after).toEqual(before);
  });

  it('вставка со сдвигом: направление по преобладающему смещению', () => {
    const rect = { r1: 1, c1: 1, r2: 1, c2: 1 };
    const mode = (to: { row: number; col: number }) =>
      (planShiftInsert('Лист1', rect, to).calls[0].params as { mode: string }).mode;
    expect(mode({ row: 5, col: 1 })).toBe('shiftDown');
    expect(mode({ row: 2, col: 4 })).toBe('shiftRight');
  });
});

describe('Вырезать и вставить', () => {
  it('Ctrl+X по столбцу и Ctrl+V — перемещение столбца целиком', () => {
    const mark = { sheetName: 'Лист1', sel: colsSel([0]), mode: 'cut' as const };
    const p = planPaste(mark, 'Лист1', { row: 0, col: 3 }, false, ROWS, COLS);
    expect(p!.calls[0].op).toBe('moveColumns');
    const { before, after } = apply(p, fullCols(0, 0));
    expect(after).toEqual(before);
  });

  it('Ctrl+C диапазона и Ctrl+V — копия', () => {
    const rect = { r1: 1, c1: 0, r2: 2, c2: 1 };
    const mark = { sheetName: 'Лист1', sel: rangeSel(rect), mode: 'copy' as const };
    const p = planPaste(mark, 'Лист1', { row: 4, col: 3 }, false, ROWS, COLS);
    const { before, after } = apply(p, rect);
    expect(after).toEqual(before);
  });
});

describe('Мелочи', () => {
  it('blocks собирает отрезки', () => {
    expect(blocks([5, 1, 2, 3, 7, 2])).toEqual([
      [1, 3],
      [5, 5],
      [7, 7],
    ]);
  });

  it('plural: 1 строка, 2 строки, 5 строк, 11 строк, 21 строка, 112 строк', () => {
    expect([1, 2, 5, 11, 21, 22, 112].map((n) => plural(n, 'word.rows'))).toEqual([
      'строка',
      'строки',
      'строк',
      'строк',
      'строка',
      'строки',
      'строк',
    ]);
  });
});

describe('Перемещение по адресу «B2:D20 → Лист2!F5»', () => {
  it('стрелки →, ->, =>; лист по умолчанию — текущий', () => {
    expect(parseAddressMove('B2:D20 → Лист2!F5', 'Данные')).toEqual({ from: "'Данные'!B2:D20", to: "'Лист2'!F5" });
    expect(parseAddressMove(' a1:b3 -> c10 ', 'Данные')).toEqual({ from: "'Данные'!A1:B3", to: 'C10' });
    expect(parseAddressMove("'Мой лист'!A1 => 'Итог 2'!B2", 'Данные')).toEqual({ from: "'Мой лист'!A1", to: "'Итог 2'!B2" });
  });

  it('непонятный ввод — null', () => {
    expect(parseAddressMove('B2:D20', 'Данные')).toBeNull();
    expect(parseAddressMove('куда-то → F5', 'Данные')).toBeNull();
  });

  it('выполняется операцией moveRange и переносит данные между листами', () => {
    const { wb, h } = book({ Данные: [['a', 'b'], [1, 2]], Лист2: [[]] });
    h.execute('', [{ op: 'moveRange', params: { ...parseAddressMove('A1:B2 → Лист2!C3', 'Данные')!, mode: 'replace' } }]);
    expect(wb.hf.getCellValue({ sheet: wb.sheetId('Лист2'), row: 3, col: 3 })).toBe(2);
    expect(wb.hf.getCellValue({ sheet: wb.sheetId('Данные'), row: 0, col: 0 })).toBeNull();
  });
});
