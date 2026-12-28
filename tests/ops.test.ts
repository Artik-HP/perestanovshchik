import { describe, expect, it } from 'vitest';
import { z } from 'zod';
import { OPERATIONS, toolDefinitions } from '../src/core/ops/registry';
import { book, formula, value } from './helpers';

const vals = (wb: ReturnType<typeof book>['wb'], sheet = 0) =>
  wb.hf.getSheetValues(wb.order[sheet]).map((r) => r.map((v) => v ?? null));

describe('Каталог', () => {
  it('у каждой операции есть имя, русское описание и JSON Schema', () => {
    for (const d of toolDefinitions()) {
      expect(d.function.description).toMatch(/[а-я]/);
      expect(d.function.parameters).toHaveProperty('type', 'object');
    }
    expect(OPERATIONS.map((o) => o.name)).toEqual([
      'moveColumns', 'moveRows', 'moveRange', 'swapRanges', 'reorderColumns',
      'sortRows', 'reverseRows', 'moveRowsByCondition', 'transpose', 'moveSheet', 'copyRange',
      'transferByKey', 'moveValuesBetweenColumns', 'moveRowsByKey', 'orderRowsLike', 'appendRows', 'groupRows', 'splitByColumn', 'packColumn',
      'moveDuplicates', 'moveBlankRows', 'moveRowsToSheet', 'splitByCount', 'fillDown', 'redistributeStock', 'selectiveMove',
      'moveEveryNth', 'moveTopRows', 'moveRowsByText', 'moveColumnsToSheet', 'moveBlankColumns',
      'copySheet', 'collectSheets', 'splitColumn', 'joinColumns', 'wrapList', 'columnsToRows', 'rowsToColumns', 'combineRows',
      'mixRows', 'moveRandomRows', 'moveRowsNear', 'moveRowsBetween', 'dealRows', 'spaceRows', 'orderColumnsLike', 'sortColumnsByTotal', 'moveColumnsByText', 'stackColumns', 'swapValues', 'shiftValues',
      'splitToRows', 'insertTotals', 'columnsToSheets', 'sheetsSideBySide', 'orderSheets',
    ]);
  });

  it('операций удаления в каталоге нет', () => {
    expect(OPERATIONS.some((o) => /delete|remove|clear/i.test(o.name))).toBe(false);
    void z;
  });
});

describe('Операции', () => {
  it('несмежные столбцы собираются в исходном порядке', () => {
    const { wb, h } = book({ Л: [['A', 'B', 'C', 'D', 'E']] });
    const r = h.execute('', [{ op: 'moveColumns', params: { columns: ['D', 'B'], target: 'end' } }]);
    expect(vals(wb)[0]).toEqual(['A', 'C', 'E', 'B', 'D']);
    expect(r.steps[0]).toBe('Столбцы «B», «D» перемещены в конец');
  });

  it('описание по-русски с названиями заголовков', () => {
    const { h } = book({ Л: [['Товар', 'Цена', 'Количество'], ['x', 1, 2]] });
    const r = h.execute('', [{ op: 'moveColumns', params: { columns: ['Цена'], target: { after: 'Количество' } } }]);
    expect(r.steps[0]).toBe('Столбец «Цена» перемещён после «Количество»');
  });

  it('несмежные строки в конец, заголовок на месте', () => {
    const { wb, h } = book({ Л: [['h'], [1], [2], [3], [4], [5]] });
    h.execute('', [{ op: 'moveRows', params: { rows: [2, { from: 4, to: 5 }], target: 'end' } }]);
    expect(vals(wb).flat()).toEqual(['h', 2, 5, 1, 3, 4]);
  });

  it('обмен диапазонов с формулами', () => {
    const { wb, h } = book({ Л: [[1, 2], [3, 4], ['=A1', '=B2']] });
    h.execute('', [{ op: 'swapRanges', params: { a: 'A1', b: 'B2' } }]);
    expect(vals(wb)).toEqual([[4, 2], [3, 1], [1, 4]]);
    expect(formula(wb, 'Л', 'A3')).toBe('=B2');
  });

  it('сортировка: числа, пустые в конце, собственный порядок', () => {
    const { wb, h } = book({ Л: [['Приоритет', 'N'], ['Низкий', 3], ['Высокий', null], ['Средний', 1]] });
    h.execute('', [{ op: 'sortRows', params: { keys: [{ column: 'Приоритет', customOrder: ['Высокий', 'Средний', 'Низкий'] }] } }]);
    expect(vals(wb).map((r) => r[0])).toEqual(['Приоритет', 'Высокий', 'Средний', 'Низкий']);
    h.execute('', [{ op: 'sortRows', params: { keys: [{ column: 'N', descending: true }] } }]);
    expect(vals(wb).map((r) => r[1] ?? null)).toEqual(['N', 3, 1, null]);
  });

  it('порядок столбцов по алфавиту и подмножеством', () => {
    const { wb, h } = book({ Л: [['Яблоко', 'Арбуз', 'Груша', 'Банан']] });
    h.execute('', [{ op: 'reorderColumns', params: { preset: 'alphabetical' } }]);
    expect(vals(wb)[0]).toEqual(['Арбуз', 'Банан', 'Груша', 'Яблоко']);
    h.execute('', [{ op: 'reorderColumns', params: { order: ['Яблоко', 'Арбуз'] } }]);
    expect(vals(wb)[0]).toEqual(['Яблоко', 'Банан', 'Груша', 'Арбуз']);
  });

  it('транспонирование: ссылки следуют за ячейками', () => {
    const { wb, h } = book({ Л: [[1, 2, 3], [4, 5, 6], [null, null, null, '=SUM(A1:C1)']] });
    h.execute('', [{ op: 'transpose', params: { range: 'A1:C2', to: 'F1' } }]);
    expect(formula(wb, 'Л', 'D3')).toBe('=SUM(F1:F3)');
    expect(value(wb, 'Л', 'G3')).toBe(6);
  });

  it('копирование сдвигает относительные ссылки, но не абсолютные', () => {
    const { wb, h } = book({ Л: [[1, '=A1+$A$1']] });
    h.execute('', [{ op: 'copyRange', params: { from: 'A1:B1', to: 'A3' } }]);
    expect(formula(wb, 'Л', 'B3')).toBe('=A3+$A$1');
  });

  it('порядок листов', () => {
    const { wb, h } = book({ A: [[1]], B: [[2]], C: [[3]] });
    h.execute('', [{ op: 'moveSheet', params: { sheet: 'C', position: 1 } }]);
    expect(wb.sheetNames()).toEqual(['C', 'A', 'B']);
    h.undo();
    expect(wb.sheetNames()).toEqual(['A', 'B', 'C']);
  });

  it('строки по условию — на новый лист с заголовком; формулы следуют', () => {
    const { wb, h } = book({
      Склад: [['Товар', 'Остаток'], ['чай', 0], ['кофе', 5], ['сахар', '0']],
      Итог: [['=Склад!A3']],
    });
    const r = h.execute('', [
      { op: 'moveRowsByCondition', params: { conditions: [{ column: 'Остаток', op: 'eq', value: '0' }], to: { sheet: 'Архив' } } },
    ]);
    expect(r.steps[0]).toBe('Строки, где «Остаток» = 0, перемещены на лист «Архив»: 2 шт.');
    expect(wb.hf.getSheetValues(wb.sheetId('Архив'))).toEqual([['Товар', 'Остаток'], ['чай', 0], ['сахар', 0]]);
    expect(wb.hf.getSheetValues(wb.sheetId('Склад'))).toEqual([['Товар', 'Остаток'], ['кофе', 5]]);
    expect(value(wb, 'Итог', 'A1')).toBe('кофе');
    h.undo();
    expect(wb.sheetNames()).toEqual(['Склад', 'Итог']);
  });
});

import { matchCondition } from '../src/core/ops/condition';
describe('matchCondition', () => {
  it('числа, текст, даты, пустые', () => {
    expect(matchCondition(0, 'eq', '0')).toBe(true);
    expect(matchCondition('1234,5', 'eq', '1 234,5')).toBe(true);
    expect(matchCondition(' Отгружен ', 'eq', 'отгружен')).toBe(true);
    expect(matchCondition('Ёлка', 'contains', 'ел')).toBe(true);
    expect(matchCondition(46086, 'gt', '01.03.2026')).toBe(true);
    expect(matchCondition('яблоко', 'gt', 'арбуз')).toBe(false);
    expect(matchCondition(null, 'empty', undefined)).toBe(true);
    expect(matchCondition(null, 'ne', '0')).toBe(true);
    expect(matchCondition(null, 'gt', '0')).toBe(false);
  });
});

describe('Вставка со сдвигом (Shift+перетаскивание)', () => {
  it('блок вверх в том же столбце: соседи сдвигаются, ничего не затирается, ссылки следуют', () => {
    const { wb, h } = book({ Л: [[1], [2], [3], [4], [5]], Ф: [['=Л!A5', '=Л!A2']] });
    const r = h.execute('', [{ op: 'moveRange', params: { from: 'A5', to: 'A2', mode: 'shiftDown' } }]);
    expect(vals(wb).flat()).toEqual([1, 5, 2, 3, 4]);
    expect(r.overwritten).toBe(0);
    expect(value(wb, 'Ф', 'A1')).toBe(5);
    expect(value(wb, 'Ф', 'B1')).toBe(2);
  });

  it('блок вниз: место вставки в координатах до изъятия', () => {
    const { wb, h } = book({ Л: [[1], [2], [3], [4], [5]] });
    h.execute('', [{ op: 'moveRange', params: { from: 'A1:A2', to: 'A5', mode: 'shiftDown' } }]);
    expect(vals(wb).flat()).toEqual([3, 4, 1, 2, 5]);
  });

  it('вправо в другой строке', () => {
    const { wb, h } = book({ Л: [['a', 'b', 'c'], ['x', 'y', null]] });
    h.execute('', [{ op: 'moveRange', params: { from: 'A2', to: 'A1', mode: 'shiftRight' } }]);
    expect(vals(wb)).toEqual([['x', 'a', 'b', 'c'], ['y']]);
  });
});

describe('Новые условия, копия по условию, обратный порядок строк', () => {
  it('≥, ≤, начинается/заканчивается, не содержит', () => {
    expect(matchCondition(5, 'ge', '5')).toBe(true);
    expect(matchCondition(4, 'ge', 5)).toBe(false);
    expect(matchCondition(5, 'le', '5,0')).toBe(true);
    expect(matchCondition('текст', 'ge', '1')).toBe(false); // текст не сравнивается как число
    expect(matchCondition('Чай зелёный', 'startsWith', 'чай')).toBe(true);
    expect(matchCondition('Чай зелёный', 'endsWith', 'зеленый')).toBe(true);
    expect(matchCondition('Чай зелёный', 'notContains', 'кофе')).toBe(true);
    expect(matchCondition('Чай зелёный', 'notContains', 'чай')).toBe(false);
    expect(matchCondition(null, 'notContains', 'чай')).toBe(true);
    expect(matchCondition(null, 'startsWith', 'чай')).toBe(false);
  });

  it('копия по условию: источник не меняется, формулы сдвигаются, одна отмена', () => {
    const { wb, h } = book({ Л: [['Товар', 'Цена', 'Х2'], ['чай', 5, '=B2*2'], ['кофе', 50, '=B3*2'], ['сок', 70, '=B4*2']] });
    const r = h.execute('', [{ op: 'moveRowsByCondition', params: { sheet: 'Л', conditions: [{ column: 'Цена', op: 'ge', value: 50 }], to: { sheet: 'Дорогие' }, copy: true } }]);
    expect(r.steps[0]).toMatch(/скопированы.*2 шт/);
    expect(wb.size(wb.sheetId('Л')).rows).toBe(4);
    expect(value(wb, 'Дорогие', 'A1')).toBe('Товар');
    expect(value(wb, 'Дорогие', 'A3')).toBe('сок');
    expect(formula(wb, 'Дорогие', 'C2')).toBe('=B2*2');
    expect(value(wb, 'Дорогие', 'C3')).toBe(140);
    h.undo();
    expect(wb.sheetNames()).toEqual(['Л']);
  });

  it('копия по условию «в конец» — понятная ошибка, ничего не меняется', () => {
    const { wb, h } = book({ Л: [['Товар', 'Цена'], ['чай', 5]] });
    expect(() => h.execute('', [{ op: 'moveRowsByCondition', params: { sheet: 'Л', conditions: [{ column: 'Цена', op: 'gt', value: 1 }], to: 'end', copy: true } }])).toThrow(/только на другой лист/);
    expect(value(wb, 'Л', 'A2')).toBe('чай');
  });

  it('обратный порядок строк: заголовок на месте, оформление едет со строкой, отмена', () => {
    const { wb, h } = book(
      { Л: [['Товар', 'Цена'], ['а', 1], ['б', 2], ['в', 3]] },
      { Л: { rowHeights: new Map([[1, 40]]) } },
    );
    h.execute('', [{ op: 'reverseRows', params: { sheet: 'Л' } }]);
    expect([value(wb, 'Л', 'A1'), value(wb, 'Л', 'A2'), value(wb, 'Л', 'A3'), value(wb, 'Л', 'A4')]).toEqual(['Товар', 'в', 'б', 'а']);
    expect(value(wb, 'Л', 'B2')).toBe(3);
    expect(wb.meta.get(wb.sheetId('Л'))!.rowHeights.get(3)).toBe(40);
    h.undo();
    expect(value(wb, 'Л', 'A2')).toBe('а');
  });

  it('обратный порядок строк с объединением на несколько строк — отказ', () => {
    const { h } = book({ Л: [['Т'], ['а'], ['б']] }, { Л: { merges: [{ r1: 1, c1: 0, r2: 2, c2: 0 }] } });
    expect(() => h.execute('', [{ op: 'reverseRows', params: { sheet: 'Л' } }])).toThrow(/объедин/i);
  });
});
