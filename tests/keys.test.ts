// Перенос значений по ключу и новые перемещения. Данные повторяют устройство файла-примера магазина:
// артикул в первом столбце («Місце зберігання»), много пустых ячеек в «Приход» и «Продажа покупателю».
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import type { RawCellContent } from 'hyperformula';
import { OPERATIONS, toolDefinitions } from '../src/core/ops/registry';
import { CoreService } from '../src/service/service';
import type { Workbook } from '../src/core/workbook';
import { book, snapshot } from './helpers';

const HEAD = ['Місце зберігання', 'Назва', 'Начало', 'Приход', 'Расход', 'Продажа покупателю', 'Категорія'];
const KEY = 'Місце зберігання';

const grid = (wb: Workbook, sheet: string) =>
  wb.hf.getSheetValues(wb.sheetId(sheet)).map((r) => r.map((v) => (v === undefined || v === '' ? null : v)));

/** Магазин Т1 — отправитель, Т9 — получатель (строки в другом порядке и с пустыми ячейками). */
function shops() {
  const Т1: RawCellContent[][] = [
    HEAD,
    ['PJ10160', 'Змазка', 5, 3, 5, 2, 'Лубриканти'],
    ['PJ10300', 'Гель', 1, 4, 1, '', 'Лубриканти'],
    ['SX0097', 'Сукня', 1, '', 1, 1, ''],
    ['ONLY-T1', 'Лише в Т1', 7, 7, 7, 7, ''],
  ];
  const Т9: RawCellContent[][] = [
    HEAD,
    ['SX0097', 'Сукня', 0, '', '', '', ''],
    ['pj10300 ', 'Гель', 2, '', 2, '', ''], // ключ с другим регистром и пробелом
    ['PJ10160', 'Змазка', 9, 7, '', '', ''],
  ];
  return book({ Т1, Т9 });
}

const run = (h: ReturnType<typeof book>['h'], params: Record<string, unknown>) =>
  h.execute('перенос', [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: KEY, columns: ['Приход', 'Продажа покупателю'], ...params } }]);

describe('Каталог: новые операции', () => {
  it('все новые операции в каталоге и у ИИ, внутренние — только у сервиса', () => {
    const names = OPERATIONS.map((o) => o.name);
    for (const n of ['transferByKey', 'moveValuesBetweenColumns', 'moveRowsByKey', 'orderRowsLike', 'appendRows', 'groupRows', 'splitByColumn', 'packColumn'])
      expect(names).toContain(n);
    const ai = toolDefinitions().map((d) => d.function.name);
    expect(ai).not.toContain('importByKey');
    expect(ai).not.toContain('clearCells');
    for (const d of toolDefinitions()) expect(d.function.description).toMatch(/[а-я]/);
  });
});

describe('Перенос по ключу: из Т1 в Т9 туда, где пустая ячейка', () => {
  it('только в пустые ячейки: занятые не тронуты, строки сопоставлены по ключу, а не по номеру', () => {
    const { wb, h } = shops();
    const r = run(h, {});
    const g = grid(wb, 'Т9');
    // SX0097: «Приход» в Т1 пусто — не переносится; «Продажа» 1 — в пустую ячейку.
    expect(g[1].slice(3, 6)).toEqual([null, null, 1]);
    // pj10300 (другой регистр и пробел): Приход 4 попал в пустую ячейку, продажи в Т1 нет.
    expect(g[2].slice(3, 6)).toEqual([4, 2, null]); // (2 — «Расход», он не переносился)
    // PJ10160: в Т9 «Приход» занят (7) — не тронут; Продажа 2 — в пустую ячейку.
    expect(g[3].slice(3, 6)).toEqual([7, null, 2]);
    expect(r.steps[0]).toBe('Из «Т1» в «Т9» по ключу «Місце зберігання» перенесено значений: 3 (строк: 3)');
    expect(r.overwritten).toBe(0);
    expect(r.notes.join('\n')).toContain('Не тронуто занятых ячеек: 1');
    expect(r.notes.join('\n')).toContain('Нет в «Т9»: 1 шт. (ONLY-T1)');
    // Источник не менялся.
    expect(grid(wb, 'Т1')[1][3]).toBe(3);
  });

  it('режим «заменять»: занятые ячейки перезаписываются и считаются затёртыми', () => {
    const { wb, h } = shops();
    const r = run(h, { fill: 'all' });
    expect(grid(wb, 'Т9')[3][3]).toBe(3); // было 7
    expect(r.overwritten).toBe(1);
  });

  it('перенос с очисткой источника (move)', () => {
    const { wb, h } = shops();
    run(h, { move: true });
    const src = grid(wb, 'Т1');
    expect(src[1].slice(3, 6)).toEqual([3, 5, null]); // PJ10160: «Приход» остался (в Т9 была занята), продажа ушла
    expect(src[2].slice(3, 6)).toEqual([null, 1, null]); // PJ10300: «Приход» 4 ушёл
    expect(src[3].slice(3, 6)).toEqual([null, 1, null]); // SX0097: продажа ушла
    expect(src[4].slice(3, 6)).toEqual([7, 7, 7]); // ONLY-T1 нет в Т9 — остаётся
  });

  it('добавление отсутствующих строк в конец получателя', () => {
    const { wb, h } = shops();
    const r = run(h, { addMissing: true });
    const g = grid(wb, 'Т9');
    expect(g).toHaveLength(5);
    expect(g[4][0]).toBe('ONLY-T1');
    expect(g[4].slice(3, 6)).toEqual([7, null, 7]);
    expect(r.notes.join('\n')).toContain('Добавлено новых строк: 1');
  });

  it('без списка столбцов переносятся все столбцы с одинаковыми названиями', () => {
    const { wb, h } = shops();
    const r = h.execute('', [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: KEY, fill: 'all' } }]);
    const g = grid(wb, 'Т9');
    expect(g[1].slice(2, 6)).toEqual([1, null, 1, 1].map((v, i) => (i === 1 ? null : v))); // Начало 1, Расход 1, Продажа 1
    expect(r.steps[0]).toMatch(/перенесено значений: \d+/);
  });

  it('столбец-источник и столбец-получатель с разными названиями', () => {
    const { wb, h } = book({
      Т1: [['Артикул', 'Остаток'], ['A1', 5], ['A2', 6]],
      Т9: [['Код', 'Склад'], ['A2', null], ['A1', null]],
    });
    h.execute('', [
      { op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Код', fromKey: 'Артикул', columns: [{ from: 'Остаток', to: 'Склад' }] } },
    ]);
    expect(grid(wb, 'Т9')).toEqual([['Код', 'Склад'], ['A2', 6], ['A1', 5]]);
  });

  it('повторяющиеся ключи сопоставляются по порядку появления', () => {
    const { wb, h } = book({
      Т1: [['Арт', 'Кол'], ['X', 1], ['X', 2], ['Y', 3]],
      Т9: [['Арт', 'Кол'], ['X', null], ['Y', null], ['X', null]],
    });
    h.execute('', [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Арт', columns: ['Кол'] } }]);
    expect(grid(wb, 'Т9').map((r) => r[1])).toEqual(['Кол', 1, 3, 2]);
  });

  it('режим пропуска повторов исключает неоднозначные строки обеих таблиц, даже при добавлении строк', () => {
    const { wb, h } = book({
      Т1: [['Арт', 'Кол'], ['X', 1], ['X', 2], ['Y', 3], ['Z', 4]],
      Т9: [['Арт', 'Кол'], ['Y', null], ['X', null], ['Y', null], ['Z', null]],
    });
    const r = run(h, { key: 'Арт', columns: ['Кол'], skipDuplicates: true, move: true, addMissing: true });
    const t9 = wb.sheetId('Т9');
    expect([1, 2, 3, 4].map((row) => wb.value(t9, row, 1))).toEqual([null, null, null, 4]);
    const t1 = wb.sheetId('Т1');
    expect([1, 2, 3, 4].map((row) => wb.value(t1, row, 1))).toEqual([1, 2, 3, null]);
    expect(r.notes).toContain('Строк пропущено из-за повторяющихся ключей: 3.');
  });

  it('поля объединённой ячейки в получателе пропускаются, данные из источника сохраняются', () => {
    const { wb, h } = book({
      Т1: [['Арт', 'Кол', 'Приход'], ['X', 1, 9], ['Y', 2, 10]],
      Т9: [['Арт', 'Кол', 'Приход'], ['X', 4, null], ['Y', 2, null]],
    }, { Т9: { merges: [{ r1: 1, r2: 1, c1: 1, c2: 2 }] } });
    const r = run(h, { key: 'Арт', columns: ['Приход'], move: true });
    expect(wb.value(wb.sheetId('Т1'), 1, 2)).toBe(9);
    expect(wb.value(wb.sheetId('Т9'), 2, 2)).toBe(10);
    expect(r.notes).toContain('Ячеек внутри объединённых областей получателя пропущено: 1.');
  });

  it('новая строка получает ключ, а при перемещении ключ остаётся и в источнике', () => {
    const { wb, h } = book({
      Т1: [['Арт', 'Кол'], ['X', 1], ['Y', 2]],
      Т9: [['Арт', 'Кол'], ['X', 0]],
    });
    run(h, { key: 'Арт', columns: ['Кол'], move: true, addMissing: true });
    expect(wb.value(wb.sheetId('Т1'), 2, 0)).toBe('Y');
    expect(wb.value(wb.sheetId('Т1'), 2, 1)).toBeNull();
    expect(grid(wb, 'Т9')[2]).toEqual(['Y', 2]);
  });

  it('фильтр по полям источника не переупорядочивает повторные ключи', () => {
    const { wb, h } = book({
      Т1: [['Артикул', 'Статус', 'Приход'], ['A1', 'Архив', 4], ['A1', 'Активен', 8], ['B2', 'Активен', 3]],
      Т9: [['Артикул', 'Приход'], ['A1', null], ['A1', null], ['B2', null]],
    });
    const r = run(h, {
      key: 'Артикул', columns: ['Приход'], move: true,
      sourceFilter: { conditions: [{ column: '#B', op: 'eq', value: 'активен' }, { column: '#C', op: 'ge', value: 5 }], join: 'and' },
    });
    expect([1, 2, 3].map((row) => wb.value(wb.sheetId('Т9'), row, 1))).toEqual([null, 8, null]);
    expect([1, 2, 3].map((row) => wb.value(wb.sheetId('Т1'), row, 2))).toEqual([4, null, 3]);
    expect(r.notes).toContain('Строк источника пропущено по условиям: 2.');
    expect(r.recipe[0].params).toMatchObject({ sourceFilter: { conditions: [{ column: 'Статус' }, { column: 'Приход' }] } });
  });

  it('добавление только новых позиций пропускает все вхождения уже известного ключа', () => {
    const { wb, h } = book({
      Т1: [['Артикул', 'Приход'], ['А1', 10], ['А1', 11], ['Б1', 7]],
      Т9: [['Артикул', 'Приход'], ['А1', 3]],
    });
    const r = run(h, { key: undefined, columns: ['Приход'], onlyMissing: true, fill: 'all', move: true });
    expect(grid(wb, 'Т9')).toEqual([['Артикул', 'Приход'], ['А1', 3], ['Б1', 7]]);
    expect(wb.value(wb.sheetId('Т1'), 1, 1)).toBe(10);
    expect(wb.value(wb.sheetId('Т1'), 2, 1)).toBe(11);
    expect(wb.value(wb.sheetId('Т1'), 3, 0)).toBe('Б1');
    expect(r.notes).toContain('Строк с уже существующим ключом пропущено: 2.');
    expect(r.overwritten).toBe(0);
    h.undo();
    expect(grid(wb, 'Т9')).toEqual([['Артикул', 'Приход'], ['А1', 3]]);
  });

  it('распознаёт артикул при непересекающихся списках и дописывает даже книгу из одного поля', () => {
    const { wb, h } = book({ Т1: [['Артикул'], ['Чай']], Т9: [['Артикул'], ['Кофе']] });
    run(h, { key: undefined, columns: undefined, onlyMissing: true });
    expect(grid(wb, 'Т9')).toEqual([['Артикул'], ['Кофе'], ['Чай']]);
  });

  it('повторное добавление после отмены не оставляет пустую строку и сохраняет формулу без ключа', () => {
    const { wb, h } = book({
      Т1: [['Артикул', 'Приход'], ['Б1', 7]],
      Т9: [['Артикул', 'Приход'], ['А1', 3], [null, '=""']],
    });
    const target = wb.sheetId('Т9');
    const options = { key: 'Артикул', columns: ['Приход'], onlyMissing: true };
    run(h, options);
    h.undo();
    run(h, options);
    expect(wb.raw(target, 2, 1)).toBe('=""');
    expect(wb.value(target, 3, 0)).toBe('Б1');
    expect(wb.value(target, 3, 1)).toBe(7);
    expect(wb.value(target, 4, 0)).toBeNull();
  });

  it('при замене сохраняет формулы с их исходными значениями и очищает только перенесённые ячейки', () => {
    const { wb, h } = book({ Т1: [['Артикул', 'Приход'], ['А1', 10], ['Б1', 11]], Т9: [['Артикул', 'Приход'], ['А1', '=2+3'], ['Б1', 6]] });
    const r = run(h, { key: 'Артикул', columns: ['Приход'], fill: 'all', keepFormulas: true, move: true });
    const target = wb.sheetId('Т9');
    expect(wb.raw(target, 1, 1)).toBe('=2+3');
    expect(wb.value(target, 2, 1)).toBe(11);
    expect(wb.value(wb.sheetId('Т1'), 1, 1)).toBe(10);
    expect(wb.value(wb.sheetId('Т1'), 2, 1)).toBeNull();
    expect(r.overwritten).toBe(1);
    expect(r.notes).toContain('Формул получателя сохранено: 1.');
  });

  it('составной ключ учитывает обе части, дописывает полные ключи и пропускает неполные', () => {
    const { wb, h } = book({
      Т1: [['Товар', 'Размер', 'Остаток'], ['К1', 'Малый', 3], ['К1', 'Большой', 8], ['К2', 'Средний', 5], ['К2', null, 9]],
      Т9: [['Код', 'Размер', 'Приход'], ['К1', 'Большой', null], ['К1', 'Малый', null]],
    });
    const before = snapshot(wb);
    run(h, { key: ['Код', 'Размер'], fromKey: ['Товар', 'Размер'], columns: [{ from: 'Остаток', to: 'Приход' }], addMissing: true });
    expect(grid(wb, 'Т9')).toEqual([
      ['Код', 'Размер', 'Приход'], ['К1', 'Большой', 8], ['К1', 'Малый', 3], ['К2', 'Средний', 5],
    ]);
    h.undo();
    expect(snapshot(wb)).toEqual(before);
  });

  it('проверяет ключи и пары столбцов до записи', () => {
    const { wb, h } = shops();
    const before = snapshot(wb);
    expect(() => run(h, { key: [KEY, 'Назва'], fromKey: KEY })).toThrow(/одинаковое число/);
    expect(() => run(h, { key: [KEY, KEY] })).toThrow(/несколько раз/);
    expect(() => run(h, { columns: [{ from: 'Приход', to: KEY }] })).toThrow(/относится к ключу/);
    expect(() => run(h, { columns: ['Приход', { from: 'Расход', to: 'Приход' }] })).toThrow(/несколько источников/);
    expect(snapshot(wb)).toEqual(before);
  });

  it('переносит текст буквально, включая ведущие нули и строку с формулой', () => {
    const { wb, h } = book({
      Т1: [['Артикул', 'Значение'], ['А01', "'007"], ['А02', "'=2+2"], ['А03', 'ЯБЛОКО']],
      Т9: [['Артикул', 'Значение'], ['А01', null], ['А02', null], ['А03', 'яблоко']],
    });
    run(h, { key: 'Артикул', columns: ['Значение'], fill: 'all' });
    expect(grid(wb, 'Т9').slice(1).map((row) => row[1])).toEqual(['007', '=2+2', 'ЯБЛОКО']);
    expect(wb.hf.getCellFormula({ sheet: wb.sheetId('Т9'), row: 2, col: 1 })).toBeUndefined();
  });

  it('ключ-число и ключ-текст совпадают: 12345 = «12345»', () => {
    const { wb, h } = book({ Т1: [['Арт', 'Кол'], [12345, 9]], Т9: [['Арт', 'Кол'], ['12345', null]] });
    h.execute('', [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Арт', columns: ['Кол'] } }]);
    expect(grid(wb, 'Т9')[1][1]).toBe(9);
  });

  it('формулы источника переносятся значениями', () => {
    const { wb, h } = book({
      Т1: [['Арт', 'Кол', 'Итого'], ['A', 2, '=B2*10']],
      Т9: [['Арт', 'Кол', 'Итого'], ['A', null, null]],
    });
    h.execute('', [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Арт' } }]);
    expect(grid(wb, 'Т9')[1]).toEqual(['A', 2, 20]);
    expect(wb.hf.getCellFormula({ sheet: wb.sheetId('Т9'), row: 1, col: 2 })).toBeUndefined();
  });

  it('числовой формат (дата, деньги) переезжает вместе со значением', () => {
    const { wb, h } = book(
      { Т1: [['Арт', 'Дата'], ['A', 45000]], Т9: [['Арт', 'Дата'], ['A', null]] },
      { Т1: { cells: new Map([['1:1', { style: { numFmt: 'dd.mm.yyyy' } }]]) } },
    );
    h.execute('', [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Арт' } }]);
    expect(wb.meta.get(wb.sheetId('Т9'))!.cells.get('1:1')?.style?.numFmt).toBe('dd.mm.yyyy');
  });

  it('одна отмена возвращает всё: значения, добавленные строки, очищенный источник', () => {
    const { wb, h } = shops();
    const before = snapshot(wb);
    run(h, { fill: 'all', move: true, addMissing: true });
    expect(snapshot(wb)).not.toEqual(before);
    h.undo();
    expect(snapshot(wb)).toEqual(before);
    h.redo();
    expect(grid(wb, 'Т9')).toHaveLength(5);
  });

  it('понятные ошибки: один лист, нет общих столбцов, нет столбца-ключа', () => {
    const { h } = shops();
    expect(() => h.execute('', [{ op: 'transferByKey', params: { sheet: 'Т1', from: 'Т1', key: KEY } }])).toThrow(/один и тот же лист/);
    expect(() => run(h, { key: 'Нет такого' })).toThrow(/Столбец «Нет такого» не найден/);
    const b = book({ А: [['Арт', 'X'], ['1', 1]], Б: [['Арт', 'Y'], ['1', null]] });
    expect(() => b.h.execute('', [{ op: 'transferByKey', params: { sheet: 'Б', from: 'А', key: 'Арт' } }])).toThrow(/нет столбцов с одинаковыми названиями/);
  });

  it('проверка «что будет» (dryRun) ничего не меняет', () => {
    const { wb, h } = shops();
    const before = snapshot(wb);
    const steps = h.dryRun([{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: KEY, columns: ['Приход'] } }]);
    expect(steps[0]).toContain('перенесено значений');
    expect(snapshot(wb)).toEqual(before);
  });
});

describe('Остальные перемещения', () => {
  it('значения столбца переносятся в другой только в пустые ячейки', () => {
    const { wb, h } = book({ Л: [['Арт', 'Приход', 'Продажа'], ['a', 1, null], ['b', 2, 5], ['c', null, 7], ['d', 4, null]] });
    const r = h.execute('', [{ op: 'moveValuesBetweenColumns', params: { from: 'Приход', to: 'Продажа' } }]);
    expect(grid(wb, 'Л')).toEqual([['Арт', 'Приход', 'Продажа'], ['a', null, 1], ['b', 2, 5], ['c', null, 7], ['d', null, 4]]);
    expect(r.steps[0]).toBe('Значения столбца «Приход» перенесены в «Продажа»: 2 шт.');
    expect(r.notes.join()).toContain('Не тронуто занятых ячеек: 1');
  });

  it('копирование вместо переноса и ограничение строк условием', () => {
    const { wb, h } = book({ Л: [['Арт', 'Приход', 'Продажа', 'Кат'], ['a', 1, null, 'X'], ['b', 2, null, 'Y']] });
    h.execute('', [
      { op: 'moveValuesBetweenColumns', params: { from: 'Приход', to: 'Продажа', copy: true, conditions: [{ column: 'Кат', op: 'eq', value: 'Y' }] } },
    ]);
    expect(grid(wb, 'Л').map((r) => r.slice(1, 3))).toEqual([['Приход', 'Продажа'], [1, null], [2, 2]]);
  });

  it('«заменять»: занятые ячейки затираются и считаются', () => {
    const { h } = book({ Л: [['А', 'Б'], [1, 9], [2, null]] });
    const r = h.execute('', [{ op: 'moveValuesBetweenColumns', params: { from: 'А', to: 'Б', fill: 'all' } }]);
    expect(r.overwritten).toBe(1);
  });

  it('пустые ячейки в столбце убираются сдвигом вверх, соседние столбцы не трогаются', () => {
    const { wb, h } = book({ Л: [['А', 'Б'], ['x', 1], [null, 2], ['y', 3], [null, 4], ['z', 5]] });
    const r = h.execute('', [{ op: 'packColumn', params: { columns: ['А'] } }]);
    expect(grid(wb, 'Л').map((r) => r[0])).toEqual(['А', 'x', 'y', 'z', null, null]);
    expect(grid(wb, 'Л').map((r) => r[1])).toEqual(['Б', 1, 2, 3, 4, 5]);
    expect(r.steps[0]).toContain('сдвинуты вверх');
  });

  it('строки группируются по значению в порядке первого появления', () => {
    const { wb, h } = book({ Л: [['Кат', 'Арт'], ['B', 1], ['A', 2], ['B', 3], [null, 4], ['A', 5]] });
    const r = h.execute('', [{ op: 'groupRows', params: { column: 'Кат' } }]);
    expect(grid(wb, 'Л').map((r) => r[1])).toEqual(['Арт', 1, 3, 2, 5, 4]);
    expect(r.steps[0]).toBe('Строки сгруппированы по столбцу «Кат»: групп 2');
  });

  it('строки раскладываются по листам по значению столбца', () => {
    const { wb, h } = book({ Л: [['Магазин', 'Арт'], ['Т1', 1], ['Т9', 2], ['т1', 3], ['Т5', 4]] });
    const r = h.execute('', [{ op: 'splitByColumn', params: { column: 'Магазин', prefix: 'М-' } }]);
    expect(wb.sheetNames()).toEqual(['Л', 'М-Т1', 'М-Т9', 'М-Т5']);
    expect(grid(wb, 'М-Т1')).toEqual([['Магазин', 'Арт'], ['Т1', 1], ['т1', 3]]);
    expect(grid(wb, 'Л')).toEqual([['Магазин', 'Арт']]);
    expect(r.steps[0]).toBe('Строки разложены по столбцу «Магазин»: листов 3, строк 4');
  });

  it('строки, которых нет в другом листе, уходят на отдельный лист', () => {
    const { wb, h } = shops();
    const r = h.execute('', [{ op: 'moveRowsByKey', params: { sheet: 'Т1', key: KEY, other: 'Т9', when: 'absent', to: { sheet: 'Нет в Т9' } } }]);
    expect(grid(wb, 'Нет в Т9').map((x) => x[0])).toEqual([KEY, 'ONLY-T1']);
    expect(grid(wb, 'Т1').map((x) => x[0])).toEqual([KEY, 'PJ10160', 'PJ10300', 'SX0097']);
    expect(r.steps[0]).toContain('Місце зберігання» нет в «Т9»');
  });

  it('строки, которые есть в другом листе, можно скопировать', () => {
    const { wb, h } = shops();
    h.execute('', [{ op: 'moveRowsByKey', params: { sheet: 'Т1', key: KEY, other: 'Т9', when: 'present', to: { sheet: 'Общие' }, copy: true } }]);
    expect(grid(wb, 'Общие')).toHaveLength(4);
    expect(grid(wb, 'Т1')).toHaveLength(5);
  });

  it('порядок строк как в другом листе: найденные — в его порядке, остальные в конце', () => {
    const { wb, h } = shops();
    h.execute('', [{ op: 'orderRowsLike', params: { sheet: 'Т1', key: KEY, like: 'Т9' } }]);
    expect(grid(wb, 'Т1').map((x) => x[0])).toEqual([KEY, 'SX0097', 'PJ10300', 'PJ10160', 'ONLY-T1']);
  });

  it('дописанная дата остаётся датой', () => {
    const { wb, h } = book({ Т9: [['Арт', 'Дата'], ['A', 46143]], Т1: [['Дата', 'Арт'], [46144, 'B']] });
    wb.meta.get(wb.sheetId('Т1'))!.cells.set('1:0', { style: { numFmt: 'dd.mm.yyyy' } } as never);
    h.execute('', [{ op: 'appendRows', params: { sheet: 'Т9', from: 'Т1' } }]);
    expect(wb.meta.get(wb.sheetId('Т9'))!.cells.get('2:1')?.style?.numFmt).toBe('dd.mm.yyyy');
  });

  it('дописывание строк: столбцы по названию, повторы по ключу пропускаются', () => {
    const { wb, h } = book({
      Т9: [['Арт', 'Кол'], ['A', 1]],
      Т1: [['Кол', 'Арт', 'Лишнее'], [5, 'A', 'x'], [6, 'B', 'y']],
    });
    const r = h.execute('', [{ op: 'appendRows', params: { sheet: 'Т9', from: 'Т1', uniqueBy: 'Арт' } }]);
    expect(grid(wb, 'Т9')).toEqual([['Арт', 'Кол'], ['A', 1], ['B', 6]]);
    expect(r.notes.join()).toContain('Пропущено строк, которые уже есть: 1');
  });
});

// ───────────────────────── между файлами ─────────────────────────

const dir = mkdtempSync(join(tmpdir(), 'perest-keys-'));

async function shopFile(name: string, rows: unknown[][]): Promise<string> {
  const b = new ExcelJS.Workbook();
  b.addWorksheet('Замовлення').addRows([HEAD, ...rows]);
  const path = join(dir, name);
  await b.xlsx.writeFile(path);
  return path;
}

const docWb = (svc: CoreService, id: string) => (svc as unknown as { docs: Map<string, { wb: Workbook }> }).docs.get(id)!.wb;

describe('Перенос по ключу между двумя файлами (магазин Т1 → магазин Т9)', () => {
  async function open() {
    const svc = new CoreService(join(dir, 'Копии'), join(dir, 'r.json'), false);
    const a = await svc.open(await shopFile(`Т1-${Math.random()}.xlsx`, [
      ['PJ10160', 'Змазка', 5, 3, 5, 2, 'Лубриканти'],
      ['PJ10300', 'Гель', 1, 4, 1, null, 'Лубриканти'],
      ['ONLY-T1', 'Лише в Т1', 7, 7, 7, 7, null],
    ]));
    const b = await svc.open(await shopFile(`Т9-${Math.random()}.xlsx`, [
      ['PJ10300', 'Гель', 2, null, 2, null, null],
      ['PJ10160', 'Змазка', 9, 7, null, null, null],
    ]));
    return { svc, a, b };
  }
  const opts = (a: { docId: string }, b: { docId: string }, extra: Record<string, unknown> = {}) => ({
    from: { docId: a.docId, sheet: 0 },
    to: { docId: b.docId, sheet: 0 },
    key: KEY,
    columns: ['Приход', 'Продажа покупателю'],
    fill: 'empty' as const,
    addMissing: false,
    move: false,
    label: 'перенос по ключу',
    ...extra,
  });

  it('предпросмотр не меняет файлы и показывает, что будет сделано', async () => {
    const { svc, a, b } = await open();
    const before = JSON.stringify(grid(docWb(svc, b.docId), 'Замовлення'));
    const r = await svc.keyPreview(opts(a, b));
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.preview).toMatchObject({ count: 2, rows: 2, busy: 1, added: 0, missingTotal: 1, missing: ['ONLY-T1'] });
    expect(r.preview.pairs).toEqual([{ from: '«Приход»', to: '«Приход»' }, { from: '«Продажа покупателю»', to: '«Продажа покупателю»' }]);
    expect(JSON.stringify(grid(docWb(svc, b.docId), 'Замовлення'))).toBe(before);
  });

  it('старый предпросмотр нельзя применить после изменения источника', async () => {
    const { svc, a, b } = await open();
    const options = opts(a, b);
    const preview = await svc.keyPreview(options);
    if (!preview.ok) throw new Error(preview.error.message);
    const before = grid(docWb(svc, b.docId), 'Замовлення');
    expect((await svc.command(a.docId, { sheet: 0, text: 'столбец B перед A' })).ok).toBe(true);
    const result = await svc.keyTransfer({ ...options, expectedVersions: preview.preview.versions });
    expect(result).toMatchObject({ ok: false, error: { code: 'transferPlanChanged' } });
    expect(grid(docWb(svc, b.docId), 'Замовлення')).toEqual(before);
  });

  it('значения попадают в пустые ячейки второго файла; первый файл не меняется', async () => {
    const { svc, a, b } = await open();
    const r = await svc.keyTransfer(opts(a, b));
    expect(r.ok).toBe(true);
    const t9 = grid(docWb(svc, b.docId), 'Замовлення');
    expect([t9[1][3], t9[1][5] ?? null]).toEqual([4, null]); // PJ10300: Приход 4, продаж в Т1 нет
    expect([t9[2][3], t9[2][5]]).toEqual([7, 2]); // PJ10160: Приход занят — не тронут, Продажа 2
    expect(grid(docWb(svc, a.docId), 'Замовлення')[1][3]).toBe(3);
    if (r.ok) expect(r.report.steps[0]).toContain('Из файла «');
  });

  it('с очисткой источника: две связанные записи истории отменяются вместе', async () => {
    const { svc, a, b } = await open();
    const srcBefore = JSON.stringify(grid(docWb(svc, a.docId), 'Замовлення'));
    const dstBefore = JSON.stringify(grid(docWb(svc, b.docId), 'Замовлення'));
    const r = await svc.keyTransfer(opts(a, b, { move: true }));
    expect(r.ok).toBe(true);
    const src = grid(docWb(svc, a.docId), 'Замовлення');
    expect(src[2].slice(3, 6)).toEqual([null, 1, null]); // PJ10300: Приход ушёл
    expect(src[3].slice(3, 6)).toEqual([7, 7, 7]); // ONLY-T1 остался
    await svc.undo(b.docId);
    expect(JSON.stringify(grid(docWb(svc, a.docId), 'Замовлення'))).toBe(srcBefore);
    expect(JSON.stringify(grid(docWb(svc, b.docId), 'Замовлення'))).toBe(dstBefore);
    await svc.redo(a.docId);
    expect(grid(docWb(svc, b.docId), 'Замовлення')[1][3]).toBe(4);
  });

  it('ручной перенос спрашивает, если будут заменены занятые ячейки', async () => {
    const { svc, a, b } = await open();
    const r = await svc.keyTransfer(opts(a, b, { fill: 'all', askOverwrite: true }));
    expect(r).toEqual({ ok: false, confirm: { overwritten: 1 } });
    expect(grid(docWb(svc, b.docId), 'Замовлення')[2][3]).toBe(7); // ничего не изменилось
  });

  it('внутри одного файла между листами — одна запись истории', async () => {
    const svc = new CoreService(join(dir, 'Копии'), join(dir, 'r.json'), false);
    const b = new ExcelJS.Workbook();
    b.addWorksheet('А').addRows([HEAD, ['K1', 'x', 1, 5, 1, 1, null]]);
    b.addWorksheet('Б').addRows([HEAD, ['K1', 'x', 1, null, 1, null, null]]);
    const path = join(dir, `одна-${Math.random()}.xlsx`);
    await b.xlsx.writeFile(path);
    const d = await svc.open(path);
    const r = await svc.keyTransfer({ ...opts(d, d), from: { docId: d.docId, sheet: 0 }, to: { docId: d.docId, sheet: 1 } });
    expect(r.ok).toBe(true);
    expect(grid(docWb(svc, d.docId), 'Б')[1][3]).toBe(5);
    expect((await svc.history(d.docId)).items).toHaveLength(1);
    const same = await svc.keyTransfer({ ...opts(d, d), to: { docId: d.docId, sheet: 0 } });
    expect(same.ok).toBe(false);
  });
});

// ───────────────────────── команды обычными словами ─────────────────────────

import { parseCommand, type ParseContext } from '../src/core/commands';

const ctx: ParseContext = { sheet: 'Т9', headers: HEAD, sheets: ['Т9', 'Т1', 'Новые', 'Архив'], rows: 4, cols: 7 };
const calls = (text: string, c: ParseContext = ctx) => {
  const r = parseCommand(text, c);
  return r.kind === 'calls' ? r.calls : r.kind;
};

describe('Команды обычными словами: перемещения по ключу', () => {
  it('«перенеси значения из листа Т1 в лист Т9 по артикулу» — перенос с очисткой источника, только в пустые', () => {
    expect(calls('перенеси значения из листа Т1 в лист Т9 по Місце зберігання')).toEqual([
      { op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Місце зберігання', move: true } },
    ]);
  });

  it('«скопируй» — без очистки; список столбцов; «с заменой»; «добавь недостающие строки»', () => {
    expect(calls('скопируй столбцы Приход и Продажа покупателю из листа Т1 в лист Т9 по «Місце зберігання» с заменой')).toEqual([
      { op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Місце зберігання', columns: ['Приход', 'Продажа покупателю'], fill: 'all' } },
    ]);
    expect(calls('скопируй значения из Т1 в Т9 по Місце зберігання и добавь недостающие строки')).toEqual([
      { op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Місце зберігання', addMissing: true } },
    ]);
  });

  it('распознаёт два столбца в составном ключе обычной команды', () => {
    expect(calls('перенеси из листа Т1 в лист Т9 по «Місце зберігання» и Категорія')).toMatchObject([
      { op: 'transferByKey', params: { key: ['Місце зберігання', 'Категорія'] } },
    ]);
  });

  it('распознаёт просьбу пропускать повторяющиеся ключи', () => {
    expect(calls('скопируй из листа Т1 в лист Т9 по «Місце зберігання», пропуская повторяющиеся ключи')).toMatchObject([
      { op: 'transferByKey', params: { key: 'Місце зберігання', skipDuplicates: true } },
    ]);
  });

  it('разбирает добавление только отсутствующих с условиями по столбцам источника', () => {
    const text = 'добавь только отсутствующие позиции из листа Т1 в лист Т9 по «Місце зберігання», если в источнике Приход > 0 и Категорія = «Тест и контроль»';
    expect(calls(text)).toMatchObject([{ op: 'transferByKey', params: {
      onlyMissing: true,
      sourceFilter: { join: 'and', conditions: [{ column: 'Приход', op: 'gt', value: '0' }, { column: 'Категорія', op: 'eq', value: 'Тест и контроль' }] },
    } }]);
  });

  it('понимает замену значений с сохранением формул', () => {
    expect(calls('скопируй из листа Т1 в лист Т9 с заменой, не заменяя формулы')).toMatchObject([
      { op: 'transferByKey', params: { fill: 'all', keepFormulas: true } },
    ]);
  });

  it('«туда, где пусто», «сюда», «не убирая из источника»', () => {
    expect(calls('перенеси Приход из листа Т1 сюда по Місце зберігання туда, где пусто, не убирая из источника')).toEqual([
      { op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Місце зберігання', columns: ['Приход'] } },
    ]);
  });

  it('«заполни пустые ячейки на листе Т9 значениями из листа Т1 по …»', () => {
    expect(calls('заполни пустые ячейки на листе Т9 значениями из листа Т1 по Місце зберігання')).toEqual([
      { op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Місце зберігання' } },
    ]);
  });

  it('листа нет — команда не понята (дальше её разберёт ИИ)', () => {
    expect(calls('перенеси значения из листа Т5 в лист Т9 по Місце зберігання')).toBe('unknown');
    expect(calls('перенеси значения из листа Т9 в лист Т9 по Місце зберігання')).toBe('unknown');
  });

  it('из столбца в столбец', () => {
    expect(calls('перенеси значения из столбца Приход в столбец Продажа покупателю')).toEqual([
      { op: 'moveValuesBetweenColumns', params: { sheet: 'Т9', from: 'Приход', to: 'Продажа покупателю' } },
    ]);
    expect(calls('скопируй значения из столбца Приход в столбец Расход с заменой где Категорія = Лубриканти')).toEqual([
      { op: 'moveValuesBetweenColumns', params: { sheet: 'Т9', from: 'Приход', to: 'Расход', fill: 'all', copy: true, conditions: [{ column: 'Категорія', op: 'eq', value: 'Лубриканти' }] } },
    ]);
  });

  it('пустые ячейки вверх', () => {
    expect(calls('убери пустые ячейки в столбце Приход')).toEqual([{ op: 'packColumn', params: { sheet: 'Т9', columns: ['Приход'] } }]);
    expect(calls('убери пустые ячейки')).toEqual([{ op: 'packColumn', params: { sheet: 'Т9' } }]);
    expect(calls('сдвинь значения столбца Приход вверх')).toEqual([{ op: 'packColumn', params: { sheet: 'Т9', columns: ['Приход'] } }]);
  });

  it('группировка и раскладка по листам', () => {
    expect(calls('сгруппируй строки по Категорія')).toEqual([{ op: 'groupRows', params: { sheet: 'Т9', column: 'Категорія' } }]);
    expect(calls('разложи строки по листам по Категорія')).toEqual([{ op: 'splitByColumn', params: { sheet: 'Т9', column: 'Категорія' } }]);
    expect(calls('разложи по листам по Категорія с префиксом К-')).toEqual([{ op: 'splitByColumn', params: { sheet: 'Т9', column: 'Категорія', prefix: 'К-' } }]);
  });

  it('строки по списку другого листа', () => {
    expect(calls('строки где Місце зберігання нет на листе Т1 на лист Новые')).toEqual([
      { op: 'moveRowsByKey', params: { sheet: 'Т9', key: 'Місце зберігання', other: 'Т1', when: 'absent', to: { sheet: 'Новые' } } },
    ]);
    expect(calls('скопируй строки где Місце зберігання есть на листе Т1 в конец')).toEqual([
      { op: 'moveRowsByKey', params: { sheet: 'Т9', key: 'Місце зберігання', other: 'Т1', when: 'present', to: 'end', copy: true } },
    ]);
  });

  it('порядок как на другом листе; дописать строки', () => {
    expect(calls('расставь строки как на листе Т1 по Місце зберігання')).toEqual([
      { op: 'orderRowsLike', params: { sheet: 'Т9', key: 'Місце зберігання', like: 'Т1' } },
    ]);
    expect(calls('допиши строки из листа Архив')).toEqual([{ op: 'appendRows', params: { sheet: 'Т9', from: 'Архив' } }]);
    expect(calls('добавь строки из листа Т1 в лист Т9 без повторов по Місце зберігання')).toEqual([
      { op: 'appendRows', params: { sheet: 'Т9', from: 'Т1', uniqueBy: 'Місце зберігання' } },
    ]);
  });

  it('все разобранные команды действительно выполняются', () => {
    const { wb, h } = shops();
    const c: ParseContext = { sheet: 'Т9', headers: HEAD, sheets: wb.sheetNames(), rows: 4, cols: 7 };
    const r = parseCommand('перенеси значения из листа Т1 в лист Т9 по Місце зберігання', c);
    expect(r.kind).toBe('calls');
    if (r.kind === 'calls') h.execute('', r.calls);
    expect(grid(wb, 'Т9')[3][5]).toBe(2);
  });

  it('прежние команды не сломаны правилами для новых', () => {
    expect(calls('столбец Приход перед Начало')).toEqual([{ op: 'moveColumns', params: { sheet: 'Т9', columns: ['Приход'], target: { before: 'Начало' } } }]);
    expect(calls('строки где Расход = 0 на лист Архив')).toMatchObject([{ op: 'moveRowsByCondition' }]);
  });
});
