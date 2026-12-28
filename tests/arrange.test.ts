// Переносы версии 1.8: расстановка строк, столбцов и листов, новые листы из таблицы и новые возможности прежних действий.
// Каждая операция проверяется вместе с отменой: Ctrl+Z обязан вернуть книгу бит в бит.
import { describe, expect, it } from 'vitest';
import { cellKey } from '../src/core/address';
import { emptyMeta } from '../src/core/meta';
import { book, formula, snapshot, value } from './helpers';

type Book = ReturnType<typeof book>;
const grid = ({ wb }: Book, sheet: string) => {
  const id = wb.sheetId(sheet);
  return wb.hf.getSheetValues(id).map((r) => Array.from({ length: wb.size(id).cols }, (_, c) => r[c] ?? null));
};
const first = (b: Book, sheet: string, col = 0) => grid(b, sheet).map((r) => r[col]);

function run(b: Book, op: string, params: Record<string, unknown>) {
  const before = snapshot(b.wb);
  const rep = b.h.execute(op, [{ op, params }]);
  const after = snapshot(b.wb);
  b.h.undo();
  expect(snapshot(b.wb), 'отмена').toEqual(before);
  b.h.redo();
  expect(snapshot(b.wb), 'повтор').toEqual(after);
  return rep;
}
const fails = (b: Book, op: string, params: Record<string, unknown>) => expect(() => b.h.execute('', [{ op, params }]));

const goods = () =>
  book({
    Товары: [
      ['Товар', 'Группа', 'Цена', 'Остаток', 'Итог'],
      ['Чай', 'напитки', 90, 5, '=C2*D2'],
      ['Хлеб', 'выпечка', 40, 0, '=C3*D3'],
      ['Сок', 'напитки', 70, 2, '=C4*D4'],
      ['Кофе', 'напитки', 900, 1, '=C5*D5'],
      ['Булка', 'выпечка', 30, 7, '=C6*D6'],
      ['Соль', null, 20, 3, '=C7*D7'],
    ],
  });
const NAMES = ['Чай', 'Хлеб', 'Сок', 'Кофе', 'Булка', 'Соль'];

describe('Порядок строк', () => {
  it('перемешать: те же строки, другой порядок, повтор команды даёт то же самое', () => {
    const [a, b] = [goods(), goods()];
    run(a, 'mixRows', {});
    run(b, 'mixRows', {});
    expect(first(a, 'Товары')).toEqual(first(b, 'Товары'));
    expect(first(a, 'Товары')[0]).toBe('Товар');
    expect(first(a, 'Товары').slice(1)).not.toEqual(NAMES);
    expect(first(a, 'Товары').slice(1).sort()).toEqual([...NAMES].sort());
    // Формула каждой строки считает свою строку.
    for (const r of grid(a, 'Товары').slice(1)) expect(r[4]).toBe((r[2] as number) * (r[3] as number));
  });
  it('другое число — другой порядок', () => {
    const orders = [1, 2, 3, 4].map((seed) => {
      const b = goods();
      run(b, 'mixRows', { seed });
      return first(b, 'Товары').join();
    });
    expect(new Set(orders).size).toBeGreaterThan(1);
  });
  it('чередовать по столбцу; строки без значения — в конце', () => {
    const b = goods();
    run(b, 'mixRows', { alternateBy: 'Группа' });
    expect(first(b, 'Товары').slice(1)).toEqual(['Чай', 'Хлеб', 'Сок', 'Булка', 'Кофе', 'Соль']);
  });
  it('случайные строки: столько, сколько просили; если строк меньше — все и предупреждение', () => {
    const b = goods();
    run(b, 'moveRandomRows', { count: 2, to: { sheet: 'Проверка' }, copy: true });
    expect(grid(b, 'Проверка')).toHaveLength(3);
    expect(grid(b, 'Товары')).toHaveLength(7);
    const c = goods();
    expect(JSON.stringify(run(c, 'moveRandomRows', { count: 50, to: { sheet: 'Проверка' } }))).toMatch(/всего строк: 6/);
    expect(grid(c, 'Проверка')).toHaveLength(7);
  });
  it('строку — рядом с другой строкой, формулы едут следом', () => {
    const b = goods();
    run(b, 'moveRowsNear', { text: 'соль', near: 'чай' });
    expect(first(b, 'Товары').slice(1)).toEqual(['Чай', 'Соль', 'Хлеб', 'Сок', 'Кофе', 'Булка']);
    expect(formula(b.wb, 'Товары', 'E3')).toBe('=C3*D3');
    run(b, 'moveRowsNear', { text: 'булка', near: 'хлеб', place: 'before' });
    expect(first(b, 'Товары').slice(1)).toEqual(['Чай', 'Соль', 'Булка', 'Хлеб', 'Сок', 'Кофе']);
    fails(b, 'moveRowsNear', { text: 'икра', near: 'чай' }).toThrow(/«икра», не найдена/);
    fails(b, 'moveRowsNear', { text: 'чай', near: 'икра' }).toThrow(/«икра», не найдена/);
  });
  it('раздел от слова до слова и до конца таблицы', () => {
    const b = goods();
    run(b, 'moveRowsBetween', { from: 'хлеб', until: 'кофе', to: { sheet: 'Раздел' } });
    expect(first(b, 'Раздел')).toEqual(['Товар', 'Хлеб', 'Сок', 'Кофе']);
    expect(first(b, 'Товары')).toEqual(['Товар', 'Чай', 'Булка', 'Соль']);
    const c = goods();
    run(c, 'moveRowsBetween', { from: 'кофе', to: { sheet: 'Раздел' }, copy: true });
    expect(first(c, 'Раздел')).toEqual(['Товар', 'Кофе', 'Булка', 'Соль']);
    fails(c, 'moveRowsBetween', { from: 'кофе', until: 'чай', to: 'end' }).toThrow(/Ниже строки/);
  });
  it('условие — к строке с номером', () => {
    const b = goods();
    run(b, 'moveRowsByCondition', { conditions: [{ column: 'Группа', op: 'eq', value: 'выпечка' }], to: { after: 2 } });
    expect(first(b, 'Товары').slice(1)).toEqual(['Чай', 'Хлеб', 'Булка', 'Сок', 'Кофе', 'Соль']);
    const c = goods();
    run(c, 'moveRowsByText', { text: 'соль', to: { before: 2 } });
    expect(first(c, 'Товары').slice(1, 3)).toEqual(['Соль', 'Чай']);
    fails(c, 'moveRowsByText', { text: 'чай', to: { before: 1 } }).toThrow(/заголовок/);
    fails(c, 'moveRowsByText', { text: 'соль', to: { before: 99 } }).toThrow(/Строки 99 нет/);
    fails(c, 'moveRowsByText', { text: 'соль', to: { before: 3 }, copy: true }).toThrow(/другой лист/);
  });
});

describe('Раздать строки поровну', () => {
  it('по очереди и подряд; лишняя строка достаётся первым листам', () => {
    const b = goods();
    run(b, 'dealRows', { parts: 4 });
    expect(first(b, 'Часть 1')).toEqual(['Товар', 'Чай', 'Булка']);
    expect(first(b, 'Часть 4')).toEqual(['Товар', 'Кофе']);
    const c = goods();
    run(c, 'dealRows', { parts: 4, by: 'block', copy: true });
    expect([1, 2, 3, 4].map((n) => first(c, `Часть ${n}`).slice(1))).toEqual([['Чай', 'Хлеб'], ['Сок', 'Кофе'], ['Булка'], ['Соль']]);
    expect(grid(c, 'Товары')).toHaveLength(7);
  });
  it('листы сотрудников; имеющийся лист дополняется, чужой «Часть 1» не трогается', () => {
    const b = book({ Т: [['Товар'], ['а'], ['б'], ['в']], Аня: [['Товар'], ['было']], 'Часть 1': [['своё']] });
    run(b, 'dealRows', { sheet: 'Т', names: ['Аня', 'Борис'], copy: true });
    expect(first(b, 'Аня')).toEqual(['Товар', 'было', 'а', 'в']);
    expect(first(b, 'Борис')).toEqual(['Товар', 'б']);
    run(b, 'dealRows', { sheet: 'Т', parts: 2 });
    expect(first(b, 'Часть 1')).toEqual(['своё']);
  });
  it('понятные отказы', () => {
    fails(goods(), 'dealRows', {}).toThrow(/на сколько листов/);
    fails(goods(), 'dealRows', { names: ['Аня', 'аня'] }).toThrow(/не должны повторяться/);
    fails(goods(), 'dealRows', { names: ['Товары', 'Аня'] }).toThrow(/один и тот же лист/);
  });
});

describe('Пустые строки между группами', () => {
  it('между группами: формулы, оформление и правила остаются при своих строках', () => {
    const m = emptyMeta('Л');
    m.cells.set(cellKey(3, 1), { style: { numFmt: '0.00' } });
    m.rowHeights.set(4, 40);
    m.autoFilter = { r1: 0, c1: 0, r2: 4, c2: 1 };
    const b = book({ Л: [['Г', 'Ч'], ['а', 1], ['а', 2], ['б', 3], ['в', 4], [null, '=SUM(B2:B5)']] }, { Л: m });
    run(b, 'spaceRows', { column: 'Г' });
    expect(first(b, 'Л')).toEqual(['Г', 'а', 'а', null, 'б', null, 'в', null, null]);
    expect(value(b.wb, 'Л', 'B9')).toBe(10);
    expect(formula(b.wb, 'Л', 'B9')).toBe('=SUM(B2:B7)');
    const after = b.wb.meta.get(0)!;
    expect(after.cells.get(cellKey(4, 1))?.style?.numFmt).toBe('0.00');
    expect(after.rowHeights.get(6)).toBe(40);
    expect(after.autoFilter).toEqual({ r1: 0, c1: 0, r2: 6, c2: 1 });
    // Второй раз вставлять некуда: пустые строки уже стоят.
    expect(JSON.stringify(b.h.execute('', [{ op: 'spaceRows', params: { column: 'Г' } }]))).toMatch(/некуда/);
  });
  it('через каждые N строк', () => {
    const b = goods();
    run(b, 'spaceRows', { every: 4 });
    expect(first(b, 'Товары')).toEqual(['Товар', 'Чай', 'Хлеб', 'Сок', 'Кофе', null, 'Булка', 'Соль']);
    fails(b, 'spaceRows', {}).toThrow(/что-то одно/);
  });
});

describe('Столбцы', () => {
  it('порядок как на другом листе', () => {
    const b = book({ А: [['Цена', 'Своё', 'Товар'], [1, 2, 3]], Б: [['Товар', 'Нет такого', 'Цена'], [0, 0, 0]] });
    const rep = run(b, 'orderColumnsLike', { sheet: 'А', like: 'Б' });
    expect(grid(b, 'А')).toEqual([['Товар', 'Цена', 'Своё'], [3, 1, 2]]);
    expect(JSON.stringify(rep)).toMatch(/Нет такого/);
  });
  it('по величине суммы: текст, даты и пустые столбцы стоят на месте', () => {
    const meta = emptyMeta('Л');
    meta.cells.set(cellKey(1, 3), { style: { numFmt: 'dd.mm.yyyy' } });
    const b = book({ Л: [['Товар', 'Т1', 'Т2', 'Дата', 'Т3'], ['а', 1, 5, 46000, 9], ['б', 2, 5, null, 9]] }, { Л: meta });
    run(b, 'sortColumnsByTotal', {});
    expect(grid(b, 'Л')[0]).toEqual(['Товар', 'Т3', 'Т2', 'Дата', 'Т1']);
    run(b, 'sortColumnsByTotal', { descending: false });
    expect(grid(b, 'Л')[0]).toEqual(['Товар', 'Т1', 'Т2', 'Дата', 'Т3']);
    fails(b, 'sortColumnsByTotal', { columns: ['Товар', 'Т1'] }).toThrow(/хотя бы два столбца/);
  });
  it('все столбцы со словом в названии', () => {
    const b = book({ Л: [['Цена опт', 'Товар', 'Цена розница', 'Остаток'], [1, 2, 3, 4]] });
    run(b, 'moveColumnsByText', { text: 'цены', target: 'end' });
    expect(grid(b, 'Л')[0]).toEqual(['Товар', 'Остаток', 'Цена опт', 'Цена розница']);
    run(b, 'moveColumnsByText', { text: 'цена', target: { after: 'Товар' } });
    expect(grid(b, 'Л')[0]).toEqual(['Товар', 'Цена опт', 'Цена розница', 'Остаток']);
  });
  it('значения под другой столбец: пустые пропускаются, ссылки следуют за значениями', () => {
    const b = book({ Л: [['Телефон', 'Телефон 2', 'Ссылка'], ['а', 'б', '=B2'], ['в', null, '=B4'], [null, 'г', 1]] });
    run(b, 'stackColumns', { columns: ['Телефон 2'], under: 'Телефон' });
    expect(first(b, 'Л')).toEqual(['Телефон', 'а', 'в', 'б', 'г']);
    expect(value(b.wb, 'Л', 'C2')).toBe('б');
    expect(value(b.wb, 'Л', 'C3')).toBe('г');
    fails(b, 'stackColumns', { columns: ['Телефон'], under: 'Телефон' }).toThrow();
  });
  it('обмен значений: заголовки и формулы остаются, формат даты едет за датой', () => {
    const meta = emptyMeta('Л');
    meta.cells.set(cellKey(1, 0), { style: { numFmt: 'dd.mm.yyyy' } });
    const b = book({ Л: [['А', 'Б', 'Ф'], [46000, 5, '=A2'], [1, 2, '=A3']] }, { Л: meta });
    run(b, 'swapValues', { a: 'А', b: 'Б', conditions: [{ column: 'А', op: 'gt', value: 100 }] });
    expect(grid(b, 'Л')).toEqual([['А', 'Б', 'Ф'], [5, 46000, 5], [1, 2, 1]]);
    expect(formula(b.wb, 'Л', 'C2')).toBe('=A2');
    const cells = b.wb.meta.get(0)!.cells;
    expect(cells.get(cellKey(1, 1))?.style?.numFmt).toBe('dd.mm.yyyy');
    expect(cells.get(cellKey(1, 0))?.style?.numFmt).toBeUndefined();
  });
  it('гиперссылка едет за своим текстом', () => {
    const meta = emptyMeta('Л');
    meta.cells.set(cellKey(1, 0), { link: 'https://example.com/a' as never });
    const b = book({ Л: [['А', 'Б'], ['сайт', null], ['x', 'y']] }, { Л: meta });
    run(b, 'swapValues', { a: 'А', b: 'Б' });
    const cells = b.wb.meta.get(0)!.cells;
    expect([cells.get(cellKey(1, 0))?.link, cells.get(cellKey(1, 1))?.link]).toEqual([undefined, 'https://example.com/a']);
  });
  it('обмен столбцов с формулами не меняет то, что они считают', () => {
    const b = book({ Л: [['А', 'Б', 'В'], ['=C2*2', 7, 10]] });
    run(b, 'swapValues', { a: 'А', b: 'Б' });
    expect(grid(b, 'Л')[1]).toEqual([7, 20, 10]);
  });
  it('сдвиг значений вниз и вверх; занятое не теряется', () => {
    const b = goods();
    run(b, 'shiftValues', { columns: ['Остаток'], by: 1 });
    expect(first(b, 'Товары', 3)).toEqual(['Остаток', null, 5, 0, 2, 1, 7, 3]);
    expect(first(b, 'Товары').slice(1, 3)).toEqual(['Чай', 'Хлеб']);
    run(b, 'shiftValues', { columns: ['Остаток'], by: -1 });
    expect(first(b, 'Товары', 3)).toEqual(['Остаток', 5, 0, 2, 1, 7, 3]);
    fails(b, 'shiftValues', { columns: ['Остаток'], by: -1 }).toThrow(/нельзя сдвинуть вверх/);
    run(b, 'shiftValues', { columns: ['Итог'], by: 2 });
    expect(formula(b.wb, 'Товары', 'E4')).toBe('=C4*D4');
  });
});

describe('Новые листы из таблицы', () => {
  it('список из ячейки — по строкам, знак находится сам', () => {
    const b = book({ Л: [['Товар', 'Размеры', 'Цена'], ['Куртка', '46; 48; 50', 100], ['Шапка', 'один', 5], ['Носки', null, 1]] });
    run(b, 'splitToRows', { column: 'Размеры', to: 'Р' });
    expect(grid(b, 'Р')).toEqual([['Товар', 'Размеры', 'Цена'], ['Куртка', 46, 100], ['Куртка', 48, 100], ['Куртка', 50, 100], ['Шапка', 'один', 5], ['Носки', null, 1]]);
    const c = book({ Л: [['Т', 'С'], ['а', 'x\r\ny\nz']] });
    run(c, 'splitToRows', { column: 'С', to: 'Р' });
    expect(first(c, 'Р', 1)).toEqual(['С', 'x', 'y', 'z']);
  });
  it('итоги под группами считаются формулами', () => {
    const b = goods();
    run(b, 'insertTotals', { column: 'Группа', sum: ['Остаток'], to: 'И' });
    expect(grid(b, 'И').map((r) => [r[0], r[1], r[3]])).toEqual([
      ['Товар', 'Группа', 'Остаток'], ['Чай', 'напитки', 5], ['Сок', 'напитки', 2], ['Кофе', 'напитки', 1], [null, 'Итого: напитки', 8],
      ['Хлеб', 'выпечка', 0], ['Булка', 'выпечка', 7], [null, 'Итого: выпечка', 7], ['Соль', null, 3], [null, 'Итого: без названия', 3], [null, 'Всего', 18],
    ]);
    expect(formula(b.wb, 'И', 'D5')).toBe('=SUM(D2:D4)');
    fails(goods(), 'insertTotals', { column: 'Группа', sum: ['Группа'] }).toThrow(/назван дважды/);
  });
  it('число, записанное текстом, попадает в итог', () => {
    const b = book({ Л: [['К', 'Ч'], ['а', "'1 200,50"], ['а', 10], ['а', 'нет']] });
    run(b, 'insertTotals', { column: 'К', sum: ['Ч'], to: 'И' });
    expect(value(b.wb, 'И', 'B5')).toBe(1210.5);
  });
  it('список длиннее, чем помещается в ячейку Excel, — понятный отказ', () => {
    const b = book({ Л: [['К', 'Т'], ...Array.from({ length: 400 }, (_, i) => ['а', String(i).padStart(4, 'я').repeat(25)])] });
    fails(b, 'combineRows', { key: ['К'], sum: ['Т'], how: 'list' }).toThrow(/32767|32 767/);
  });
  it('общий итог верен, когда групп больше, чем Excel принимает в одной функции', () => {
    const b = book({ Л: [['К', 'Ч'], ...Array.from({ length: 450 }, (_, i) => [`к${i}`, i])] });
    run(b, 'insertTotals', { column: 'К', sum: ['Ч'], to: 'И' });
    expect(value(b.wb, 'И', 'B902')).toBe((449 * 450) / 2);
    expect(formula(b.wb, 'И', 'B902')).toBe('=SUM(B2:B901)/2');
    const few = book({ Л: [['К', 'Ч'], ['а', 1], ['б', 2], ['а', 3]] });
    run(few, 'insertTotals', { column: 'К', sum: ['Ч'], to: 'И' });
    expect([formula(few.wb, 'И', 'B7'), value(few.wb, 'И', 'B7')]).toEqual(['=SUM(B4,B6)', 6]);
  });
  it('каждый столбец на свой лист', () => {
    const b = book({ Л: [['Товар', 'Т1', 'Т9'], ['а', 1, null], ['б', 2, 3]] });
    run(b, 'columnsToSheets', { columns: ['Т1', 'Т9'], keep: ['Товар'] });
    expect(grid(b, 'Т1')).toEqual([['Товар', 'Т1'], ['а', 1], ['б', 2]]);
    expect(grid(b, 'Т9')).toEqual([['Товар', 'Т9'], ['б', 3]]);
  });
  it('листы рядом: одинаковые заголовки подписаны листом', () => {
    const b = book({ Т1: [['Товар', 'Ост'], ['а', 1]], Т9: [['Товар', 'Цена'], ['б', 2], ['в', 3]], Пусто: [[]] });
    run(b, 'sheetsSideBySide', { to: 'Р' });
    expect(grid(b, 'Р')).toEqual([['Товар (Т1)', 'Ост', null, 'Товар (Т9)', 'Цена'], ['а', 1, null, 'б', 2], [null, null, null, 'в', 3]]);
    fails(goods(), 'sheetsSideBySide', {}).toThrow(/хотя бы два листа/);
  });
  it('порядок листов: числа по величине, свой порядок, обратный', () => {
    const b = book({ 'Лист 10': [[1]], Итоги: [[1]], 'Лист 2': [[1]] });
    run(b, 'orderSheets', { preset: 'alphabetical' });
    expect(b.wb.sheetNames()).toEqual(['Итоги', 'Лист 2', 'Лист 10']);
    run(b, 'orderSheets', { preset: 'reverse' });
    expect(b.wb.sheetNames()).toEqual(['Лист 10', 'Лист 2', 'Итоги']);
    run(b, 'orderSheets', { order: ['Лист 2'] });
    expect(b.wb.sheetNames()).toEqual(['Лист 2', 'Лист 10', 'Итоги']);
    fails(b, 'orderSheets', {}).toThrow(/что-то одно/);
  });
});

describe('Новые возможности прежних действий', () => {
  it.each([
    ['sum', 8], ['avg', 2.6666666667], ['max', 5], ['min', 1], ['count', 3], ['list', '5, 2, 1'],
  ])('одинаковые строки в одну: %s', (how, want) => {
    const b = goods();
    run(b, 'combineRows', { key: ['Группа'], sum: ['Остаток'], how, to: 'И' });
    const row = grid(b, 'И').find((r) => r.includes('напитки'))!;
    expect(row[3]).toEqual(want);
  });
  it('строки в столбцы: среднее вместо суммы', () => {
    const b = book({ Л: [['Т', 'М', 'Ч'], ['а', 'x', 2], ['а', 'x', 4], ['а', 'y', 5]] });
    run(b, 'rowsToColumns', { rows: ['Т'], column: 'М', values: 'Ч', how: 'avg', to: 'И' });
    expect(grid(b, 'И')).toEqual([['Т', 'x', 'y'], ['а', 3, 5]]);
  });
  it('заполнить пустые снизу и слева', () => {
    const b = book({ Л: [['А', 'Б'], [null, 1], ['x', null], [null, 2], ['y', null]] });
    run(b, 'fillDown', { columns: ['А'], direction: 'up' });
    expect(first(b, 'Л')).toEqual(['А', 'x', 'x', 'y', 'y']);
    run(b, 'fillDown', { direction: 'right' });
    expect(first(b, 'Л', 1)).toEqual(['Б', 1, 'x', 2, 'y']);
  });
  it('скопировать строки по листам — исходная таблица остаётся', () => {
    const b = goods();
    run(b, 'splitByColumn', { column: 'Группа', copy: true });
    expect(first(b, 'выпечка')).toEqual(['Товар', 'Хлеб', 'Булка']);
    expect(grid(b, 'Товары')).toHaveLength(7);
  });
  it('сортировка месяцев по календарю; незнакомые слова — в конце, второй ключ работает', () => {
    const b = book({ Л: [['Месяц', 'Ч'], ['март', 1], ['итого', 2], ['Январь', 3], ['прочее', 1], ['фев', 5], ['март', 0]] });
    run(b, 'sortRows', { keys: [{ column: 'Месяц', as: 'calendar' }, { column: 'Ч' }] });
    expect(grid(b, 'Л').slice(1)).toEqual([['Январь', 3], ['фев', 5], ['март', 0], ['март', 1], ['прочее', 1], ['итого', 2]]);
  });
  it('сортировка по длине текста', () => {
    const b = book({ Л: [['Т'], ['ббб'], ['аааа'], ['я']] });
    run(b, 'sortRows', { keys: [{ column: 'Т', as: 'length', descending: true }] });
    expect(first(b, 'Л').slice(1)).toEqual(['аааа', 'ббб', 'я']);
  });
});
