// Встроенный разборщик команд: обязательные примеры из ТЗ выполняются без ИИ, остальное — по шаблонам.
import { describe, expect, it } from 'vitest';
import { closestExample, parseCommand, type ParseContext } from '../src/core/commands';
import { allExamples } from '../src/core/command-help';
import { book, value } from './helpers';

const HEAD = ['Товар', 'Цена', 'Количество', 'Сумма', 'Остаток', 'Дата'];
const ctx: ParseContext = { sheet: 'Склад', headers: HEAD, sheets: ['Склад', 'Архив'] };

function calls(text: string) {
  const r = parseCommand(text, ctx);
  if (r.kind !== 'calls') throw new Error(`не понято: ${text}`);
  return r.calls;
}

function sample() {
  const rows: (string | number)[][] = [HEAD];
  for (let i = 1; i <= 12; i++) rows.push([`т${i}`, i * 10, i, `=B${i + 1}*C${i + 1}`, i % 3 === 0 ? 0 : i, 46000 + i]);
  return book({ Склад: rows, Архив: [['Товар']] });
}

const headersOf = (wb: ReturnType<typeof sample>['wb'], sheet = 'Склад') => wb.headers(wb.sheetId(sheet));

describe('Обязательные примеры ТЗ выполняются встроенным разборщиком', () => {
  it('«переместить столбец Цена после Количество»', () => {
    const { wb, h } = sample();
    h.execute('', calls('переместить столбец Цена после Количество'));
    expect(headersOf(wb)).toEqual(['Товар', 'Количество', 'Цена', 'Сумма', 'Остаток', 'Дата']);
  });

  it('«столбец C перед A»', () => {
    const { wb, h } = sample();
    h.execute('', calls('столбец C перед A'));
    expect(headersOf(wb).slice(0, 3)).toEqual(['Количество', 'Товар', 'Цена']);
  });

  it('«строки 5-10 в конец»', () => {
    const { wb, h } = sample();
    h.execute('', calls('строки 5-10 в конец'));
    // Строки 5–10 — товары т4…т9; после них в конце.
    expect(value(wb, 'Склад', 'A5')).toBe('т10');
    expect(value(wb, 'Склад', 'A8')).toBe('т4');
    expect(value(wb, 'Склад', 'A13')).toBe('т9');
  });

  it('«поменять местами столбцы B и E»', () => {
    const { wb, h } = sample();
    h.execute('', calls('поменять местами столбцы B и E'));
    expect(headersOf(wb)).toEqual(['Товар', 'Остаток', 'Количество', 'Сумма', 'Цена', 'Дата']);
  });

  it('«строки где Остаток = 0 на лист Архив»', () => {
    const { wb, h } = sample();
    h.execute('', calls('строки где Остаток = 0 на лист Архив'));
    expect(value(wb, 'Архив', 'A2')).toBe('т3');
    expect(value(wb, 'Архив', 'A5')).toBe('т12');
    expect(wb.size(wb.sheetId('Склад')).rows).toBe(9);
  });
});

describe('Разбор', () => {
  it('падежи и кавычки: «Цену сразу после Количества», «"Сумма" в начало»', () => {
    expect(calls('поставь Цену сразу после Количества')).toEqual([
      { op: 'moveColumns', params: { sheet: 'Склад', columns: ['Цена'], target: { after: 'Количество' } } },
    ]);
    expect(calls('«Сумма» и Дата в начало')[0].params).toMatchObject({ columns: ['Сумма', 'Дата'], target: 'start' });
  });

  it('несколько действий через «затем» — одна транзакция', () => {
    const c = calls('перенеси Цену после Количества, затем отсортируй по Дате по убыванию');
    expect(c.map((x) => x.op)).toEqual(['moveColumns', 'sortRows']);
    expect(c[1].params).toEqual({ sheet: 'Склад', keys: [{ column: 'Дата', descending: true }] });
  });

  it('«… и отсортируй …» тоже делит команду', () => {
    expect(calls('перенеси Цену после Количества и отсортируй по дате').map((x) => x.op)).toEqual(['moveColumns', 'sortRows']);
  });

  it('сортировка по нескольким столбцам', () => {
    expect(calls('отсортируй по Товару, затем по Сумме по убыванию')[0].params).toEqual({
      sheet: 'Склад',
      keys: [
        { column: 'Товар', descending: false },
        { column: 'Сумма', descending: true },
      ],
    });
  });

  it('строки: перед, после, на место, списком', () => {
    expect(calls('строку 5 перед 2')[0].params).toMatchObject({ rows: [5], target: { before: 2 } });
    expect(calls('строку 5 на место 2')[0].params).toMatchObject({ target: { before: 2 } });
    expect(calls('строку 2 на место 5')[0].params).toMatchObject({ target: { after: 5 } });
    expect(calls('строки 3, 5 и 7-9 наверх')[0].params).toMatchObject({ rows: [3, 5, { from: 7, to: 9 }], target: 'start' });
  });

  it('условия: «или», «содержит», «пусто», значение с регистром', () => {
    expect(calls('строки где Товар содержит «Чай» или Остаток пусто в конец')[0].params).toEqual({
      sheet: 'Склад',
      conditions: [
        { column: 'Товар', op: 'contains', value: 'Чай' },
        { column: 'Остаток', op: 'empty' },
      ],
      join: 'or',
      to: 'end',
    });
    // Новый лист сохраняет написание пользователя.
    expect(calls('строки где Цена > 100 на лист Дорогие')[0].params).toMatchObject({ to: { sheet: 'Дорогие' } });
    // «равн» внутри названия — не знак сравнения.
    const c = parseCommand('строки где Сравнение = 1 в конец', { ...ctx, headers: ['Сравнение'] });
    expect(c.kind === 'calls' && c.calls[0].params).toMatchObject({ conditions: [{ column: 'Сравнение', op: 'eq', value: '1' }] });
  });

  it('диапазоны: перенос, копирование, транспонирование, адрес со стрелкой', () => {
    expect(calls('перенеси B2:D20 в Архив!F5')[0]).toEqual({ op: 'moveRange', params: { from: "'Склад'!B2:D20", to: "'Архив'!F5", mode: 'replace' } });
    expect(calls('B2:D20 → F5')[0].params).toMatchObject({ to: 'F5' });
    expect(calls('скопируй A1:B5 в D1')[0].op).toBe('copyRange');
    expect(calls('транспонируй A1:C5 в F1')[0]).toEqual({ op: 'transpose', params: { range: "'Склад'!A1:C5", to: 'F1' } });
  });

  it('листы и порядок столбцов', () => {
    expect(calls('лист архив в начало')[0]).toEqual({ op: 'moveSheet', params: { sheet: 'Архив', position: 1 } });
    expect(calls('столбцы по алфавиту')[0].params).toMatchObject({ preset: 'alphabetical' });
    expect(calls('столбцы в обратном порядке')[0].params).toMatchObject({ preset: 'reverse' });
  });

  it('обмен строк — два шага, результат верный', () => {
    const { wb, h } = sample();
    h.execute('', calls('поменяй местами строки 3 и 7'));
    expect(value(wb, 'Склад', 'A3')).toBe('т6');
    expect(value(wb, 'Склад', 'A7')).toBe('т2');
    expect(value(wb, 'Склад', 'A4')).toBe('т3');
  });

  it('рецепт', () => {
    expect(parseCommand('выполни рецепт «Отчёт для бухгалтерии»', ctx)).toEqual({ kind: 'recipe', name: 'Отчёт для бухгалтерии' });
  });

  it('непонятое — unknown и ближайший пример', () => {
    expect(parseCommand('сгруппируй все столбцы с ценами в конце', ctx).kind).toBe('unknown');
    expect(parseCommand('привет', ctx).kind).toBe('unknown');
    const examples = allExamples();
    expect(closestExample('строки где статус оплачен', examples)).toMatch(/строки где/);
  });
});

describe('Расширенные шаблоны команд', () => {
  const full: ParseContext = { ...ctx, rows: 13, cols: 6, sheets: ['Склад', 'Архив', 'Итоги'] };
  const p = (text: string, c: ParseContext = full) => {
    const r = parseCommand(text, c);
    if (r.kind !== 'calls') throw new Error(`не понято: ${text}`);
    return r.calls;
  };

  it('условия ≥, ≤, «больше или равно», «не меньше», «начинается с», «не содержит»', () => {
    const cond = (text: string) => (p(text)[0].params as { conditions: unknown[] }).conditions;
    expect(cond('строки где Цена >= 50 в конец')).toEqual([{ column: 'Цена', op: 'ge', value: '50' }]);
    expect(cond('строки где Цена<=20 в начало')).toEqual([{ column: 'Цена', op: 'le', value: '20' }]);
    expect(cond('строки где Цена больше или равно 50 и Остаток не меньше 1 в конец')).toEqual([
      { column: 'Цена', op: 'ge', value: '50' },
      { column: 'Остаток', op: 'ge', value: '1' },
    ]);
    expect(cond('строки где Товар начинается с т1 на лист Архив')).toEqual([{ column: 'Товар', op: 'startsWith', value: 'т1' }]);
    expect(cond('строки где Товар заканчивается на 2 в конец')).toEqual([{ column: 'Товар', op: 'endsWith', value: '2' }]);
    expect(cond('строки где Товар не содержит т1 в конец')).toEqual([{ column: 'Товар', op: 'notContains', value: 'т1' }]);
  });

  it('копирование по условию оставляет строки на месте', () => {
    const { wb, h } = sample();
    const c = p('скопируй строки где Остаток = 0 на лист Архив');
    expect(c[0].params).toMatchObject({ copy: true, to: { sheet: 'Архив' } });
    h.execute('', c);
    expect(wb.size(wb.sheetId('Склад')).rows).toBe(13);
    expect(wb.size(wb.sheetId('Архив')).rows).toBe(5); // заголовок + 4 строки
    expect(value(wb, 'Архив', 'A2')).toBe('т3');
  });

  it('строки в обратном порядке', () => {
    for (const text of ['переверни строки', 'строки в обратном порядке', 'обратный порядок строк']) expect(p(text)).toEqual([{ op: 'reverseRows', params: { sheet: 'Склад' } }]);
    const { wb, h } = sample();
    h.execute('', p('переверни строки'));
    expect(value(wb, 'Склад', 'A1')).toBe('Товар');
    expect(value(wb, 'Склад', 'A2')).toBe('т12');
    expect(value(wb, 'Склад', 'A13')).toBe('т1');
    expect(value(wb, 'Склад', 'D2')).toBe(120 * 12); // формула Сумма поехала вместе со строкой
  });

  it('столбец на место N, порядковым словом и сдвигом', () => {
    const run = (text: string) => {
      const { wb, h } = sample();
      h.execute('', p(text));
      return headersOf(wb);
    };
    expect(run('Сумму на место 2')).toEqual(['Товар', 'Сумма', 'Цена', 'Количество', 'Остаток', 'Дата']);
    expect(run('Товар третьим')).toEqual(['Цена', 'Количество', 'Товар', 'Сумма', 'Остаток', 'Дата']);
    expect(run('столбец Дата на 2-е место')).toEqual(['Товар', 'Дата', 'Цена', 'Количество', 'Сумма', 'Остаток']);
    expect(run('Остаток влево на 2')).toEqual(['Товар', 'Цена', 'Остаток', 'Количество', 'Сумма', 'Дата']);
    expect(run('Цену правее')).toEqual(['Товар', 'Количество', 'Цена', 'Сумма', 'Остаток', 'Дата']);
    expect(run('сдвинь Товар на 10 вправо')).toEqual(['Цена', 'Количество', 'Сумма', 'Остаток', 'Дата', 'Товар']);
  });

  it('явный порядок столбцов и обмен «… местами» в конце', () => {
    expect(p('столбцы в порядке: Дата, Товар, Сумма')).toEqual([{ op: 'reorderColumns', params: { sheet: 'Склад', order: ['Дата', 'Товар', 'Сумма'] } }]);
    expect(p('порядок столбцов: C, A')[0].params).toMatchObject({ order: ['#C', '#A'] });
    expect(p('поменяй Цену и Сумму местами')).toEqual([{ op: 'reorderColumns', params: { sheet: 'Склад', order: ['Сумма', 'Цена'] } }]);
  });

  it('сдвиг строк и «первая/последняя строка»', () => {
    expect(p('строку 6 вверх на 2')[0].params).toEqual({ sheet: 'Склад', rows: [6], target: { before: 4 } });
    expect(p('строки 3-4 ниже на 1')[0].params).toEqual({ sheet: 'Склад', rows: [{ from: 3, to: 4 }], target: { after: 5 } });
    expect(p('строку 3 вверх на 5')[0].params).toMatchObject({ target: 'start' });
    expect(p('строку 10 вниз на 9')[0].params).toMatchObject({ target: 'end' });
    expect(p('строку 7 выше')[0].params).toMatchObject({ target: { before: 6 } });
    expect(p('первую строку в конец')[0].params).toEqual({ sheet: 'Склад', rows: [2], target: 'end' });
    expect(p('последнюю строку в начало')[0].params).toEqual({ sheet: 'Склад', rows: [13], target: 'start' });
  });

  it('листы: перед/после другого, порядковым словом, обмен', () => {
    const order = (text: string) => {
      const { wb, h } = book({ Склад: [['а']], Архив: [['б']], Итоги: [['в']] });
      h.execute('', p(text));
      return wb.sheetNames();
    };
    expect(order('лист Итоги перед Складом')).toEqual(['Итоги', 'Склад', 'Архив']);
    expect(order('лист Склад после листа Итоги')).toEqual(['Архив', 'Итоги', 'Склад']);
    expect(order('лист Итоги вторым')).toEqual(['Склад', 'Итоги', 'Архив']);
    expect(order('поменяй местами листы Склад и Итоги')).toEqual(['Итоги', 'Архив', 'Склад']);
  });

  it('сортировка: направление перед названием, столбец перед «по убыванию», свой список', () => {
    expect(p('отсортируй по убыванию Суммы')[0].params).toEqual({ sheet: 'Склад', keys: [{ column: 'Сумма', descending: true }] });
    expect(p('отсортируй Цену по убыванию')[0].params).toEqual({ sheet: 'Склад', keys: [{ column: 'Цена', descending: true }] });
    expect(p('отсортируй по Товару в порядке: т3, т1, т2')[0].params).toEqual({ sheet: 'Склад', keys: [{ column: 'Товар', customOrder: ['т3', 'т1', 'т2'] }] });
  });

  it('«выделенное»: адрес берётся из выделения', () => {
    const sel = { ...full, selection: { r1: 1, c1: 1, r2: 3, c2: 2 } };
    expect(p('транспонируй выделенное в H1', sel)).toEqual([{ op: 'transpose', params: { range: "'Склад'!B2:C4", to: 'H1' } }]);
    expect(p('скопируй выделенное в Архив!A5', sel)).toEqual([{ op: 'copyRange', params: { from: "'Склад'!B2:C4", to: "'Архив'!A5" } }]);
    expect(p('выделенные строки в конец', sel)[0]).toEqual({ op: 'moveRows', params: { sheet: 'Склад', rows: [{ from: 2, to: 4 }], target: 'end' } });
    expect(p('выделенные столбцы в начало', sel)[0].params).toMatchObject({ columns: ['#B', '#C'], target: 'start' });
    expect(parseCommand('транспонируй выделенное', full).kind).toBe('unknown'); // нет выделения
  });
});
