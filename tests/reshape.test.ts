// Переносы версии 1.7: отбор строк, столбцы на лист, копия листа, сборка листов, изменение формы таблицы.
// Каждая операция проверяется вместе с отменой: Ctrl+Z обязан вернуть книгу бит в бит.
import { describe, expect, it } from 'vitest';
import { cellKey } from '../src/core/address';
import { emptyMeta } from '../src/core/meta';
import { splitText } from '../src/core/ops/reshape';
import { textMatcher } from '../src/core/ops/pick';
import { book, formula, snapshot, value } from './helpers';

/** Значения листа; короткие строки дополнены пустыми, чтобы таблица была прямоугольной. */
const grid = (wb: ReturnType<typeof book>['wb'], sheet: string) => {
  const id = wb.sheetId(sheet);
  return wb.hf.getSheetValues(id).map((r) => Array.from({ length: wb.size(id).cols }, (_, c) => r[c] ?? null));
};

/** Выполняет шаг, проверяет отмену и повтор, возвращает отчёт. */
function run(b: ReturnType<typeof book>, op: string, params: Record<string, unknown>) {
  const before = snapshot(b.wb);
  const rep = b.h.execute(op, [{ op, params }]);
  const after = snapshot(b.wb);
  b.h.undo();
  expect(snapshot(b.wb), 'отмена').toEqual(before);
  b.h.redo();
  expect(snapshot(b.wb), 'повтор').toEqual(after);
  return rep;
}

const goods = () =>
  book({
    Товары: [
      ['Товар', 'Цена', 'Остаток'],
      ['Молоко 3,2%', 90, 5],
      ['Хлеб', 40, 0],
      ['Сыр', 700, 2],
      ['Чай', 'нет', 9],
      ['Кофе', 900, 1],
      ['Соль', 40, 7],
    ],
  });

describe('Каждая N-я строка', () => {
  it('считает строки под заголовком', () => {
    const b = goods();
    run(b, 'moveEveryNth', { step: 2, to: { sheet: 'Проба' } });
    expect(grid(b.wb, 'Проба').map((r) => r[0])).toEqual(['Товар', 'Хлеб', 'Чай', 'Соль']);
    expect(grid(b.wb, 'Товары').map((r) => r[0])).toEqual(['Товар', 'Молоко 3,2%', 'Сыр', 'Кофе']);
  });
  it('start задаёт первую строку, копия оставляет источник', () => {
    const b = goods();
    run(b, 'moveEveryNth', { step: 3, start: 1, to: { sheet: 'Проба' }, copy: true });
    expect(grid(b.wb, 'Проба').map((r) => r[0])).toEqual(['Товар', 'Молоко 3,2%', 'Чай']);
    expect(grid(b.wb, 'Товары')).toHaveLength(7);
  });
  it('копия на тот же лист и перенос на свой же лист запрещены', () => {
    expect(() => goods().h.execute('', [{ op: 'moveEveryNth', params: { step: 2, to: 'end', copy: true } }])).toThrow(/другой лист/);
    expect(() => goods().h.execute('', [{ op: 'moveEveryNth', params: { step: 2, to: { sheet: 'товары' } } }])).toThrow(/один и тот же лист/);
  });
});

describe('Самые большие и самые маленькие', () => {
  it('на лист — по убыванию, строки без числа не участвуют', () => {
    const b = goods();
    const rep = run(b, 'moveTopRows', { column: 'Цена', count: 2, to: { sheet: 'Топ' } });
    expect(grid(b.wb, 'Топ').map((r) => r[0])).toEqual(['Товар', 'Кофе', 'Сыр']);
    expect(rep.notes.join()).toContain('без числа');
  });
  it('в начало листа — тоже по порядку; равные — кто выше', () => {
    const b = goods();
    run(b, 'moveTopRows', { column: 'Цена', count: 3, which: 'smallest', to: 'start' });
    expect(grid(b.wb, 'Товары').map((r) => r[0])).toEqual(['Товар', 'Хлеб', 'Соль', 'Молоко 3,2%', 'Сыр', 'Чай', 'Кофе']);
  });
  it('строк меньше, чем просили, — берёт все с числом', () => {
    const b = goods();
    run(b, 'moveTopRows', { column: 'Цена', count: 100, to: { sheet: 'Топ' }, copy: true });
    expect(grid(b.wb, 'Топ')).toHaveLength(6);
  });
});

describe('Строки со словом', () => {
  it('окончание не важно, но часть чужого слова не подходит', () => {
    const m = textMatcher('молоком', false);
    expect(m('Молоко 3,2%')).toBe(true);
    expect(m('Сгущённое молоко')).toBe(true);
    expect(m('Молокоотсос')).toBe(false);
    expect(textMatcher('чай', false)('Случай')).toBe(false);
    expect(textMatcher('чай', true)('Случайный')).toBe(true);
    expect(textMatcher('чай зелёный', false)('Чай чёрный')).toBe(false);
    expect(textMatcher('3,2%', true)('Молоко 3,2%')).toBe(true);
  });
  it('ищет во всех столбцах или в названных', () => {
    const b = goods();
    run(b, 'moveRowsByText', { text: 'нет', to: 'end' });
    expect(grid(b.wb, 'Товары').at(-1)![0]).toBe('Чай');
    const c = goods();
    const rep = run(c, 'moveRowsByText', { text: 'нет', columns: ['Товар'], to: 'end' });
    expect(rep.steps[0]).toContain('не найдено');
  });
});

describe('Столбцы на другой лист', () => {
  const calc = () =>
    book({
      Лист: [
        ['Товар', 'Цена', 'Шт', 'Сумма'],
        ['Чай', 10, 2, '=B2*C2'],
        ['Сыр', 5, 3, '=B3*C3'],
      ],
    });
  it('перенос: формулы продолжают считать по перенесённым столбцам', () => {
    const b = calc();
    run(b, 'moveColumnsToSheet', { columns: ['Цена'], to: { sheet: 'Прайс' } });
    expect(grid(b.wb, 'Прайс')).toEqual([['Цена'], [10], [5]]);
    expect(grid(b.wb, 'Лист')).toEqual([['Товар', 'Шт', 'Сумма'], ['Чай', 2, 20], ['Сыр', 3, 15]]);
  });
  it('копия: формула на новом листе считает по исходному', () => {
    const b = calc();
    run(b, 'moveColumnsToSheet', { columns: ['Товар', 'Сумма'], to: { sheet: 'Отчёт' }, copy: true });
    expect(grid(b.wb, 'Отчёт')).toEqual([['Товар', 'Сумма'], ['Чай', 20], ['Сыр', 15]]);
    expect(formula(b.wb, 'Отчёт', 'B2')).toContain('Лист');
    expect(grid(b.wb, 'Лист')[0]).toHaveLength(4);
  });
  it('на имеющийся лист — справа и с предупреждением о порядке строк', () => {
    const b = book({ А: [['Код', 'Цена'], [1, 10]], Б: [['Код'], [1]] });
    const rep = run(b, 'moveColumnsToSheet', { columns: ['Цена'], to: { sheet: 'Б' } });
    expect(grid(b.wb, 'Б')).toEqual([['Код', 'Цена'], [1, 10]]);
    expect(rep.notes.join()).toContain('по ключу');
  });
  it('все столбцы сразу и несуществующий столбец', () => {
    const b = calc();
    run(b, 'moveColumnsToSheet', { columns: ['A', 'B', 'C', 'D'], to: { sheet: 'Всё' } });
    expect(grid(b.wb, 'Всё')[1]).toEqual(['Чай', 10, 2, 20]);
    expect(() => calc().h.execute('', [{ op: 'moveColumnsToSheet', params: { columns: ['#Z'], to: { sheet: 'Б' } } }])).toThrow(/не найден/);
  });
});

it('пустые столбцы уходят в конец, заголовок не мешает', () => {
  const b = book({ Лист: [['А', 'Пусто', 'Б', null], [1, null, 2, null], [3, null, 4, null]] });
  const rep = run(b, 'moveBlankColumns', {});
  expect(grid(b.wb, 'Лист')[0].slice(0, 3)).toEqual(['А', 'Б', 'Пусто']);
  expect(rep.steps[0]).toContain('Пусто');
  expect(run(goods(), 'moveBlankColumns', {}).steps[0]).toContain('не найдено');
});

describe('Копия листа', () => {
  it('формулы копии считают по копии, порядок вкладок и оформление сохраняются', () => {
    const meta = { ...emptyMeta('Лист'), colWidths: new Map([[0, 33]]), merges: [{ r1: 3, c1: 0, r2: 3, c2: 1 }] };
    const b = book({ Лист: [['А', 'Б'], [1, '=A2*2'], [2, "='Другой'!A1"]], Другой: [[7]] }, { Лист: meta });
    run(b, 'copySheet', { sheet: 'Лист' });
    expect(b.wb.sheetNames()).toEqual(['Лист', 'Лист (2)', 'Другой']);
    b.wb.hf.setCellContents({ sheet: b.wb.sheetId('Лист (2)'), row: 1, col: 0 }, 50);
    expect(value(b.wb, 'Лист (2)', 'B2')).toBe(100);
    expect(value(b.wb, 'Лист', 'B2')).toBe(2);
    expect(value(b.wb, 'Лист (2)', 'B3')).toBe(7);
    expect(b.wb.meta.get(b.wb.sheetId('Лист (2)'))!.colWidths.get(0)).toBe(33);
    expect(b.wb.meta.get(b.wb.sheetId('Лист (2)'))!.merges).toHaveLength(1);
  });
  it('имя копии: занятое получает номер, запрещённые знаки убираются', () => {
    const b = goods();
    run(b, 'copySheet', { name: 'Итог/2026' });
    expect(b.wb.sheetNames()).toEqual(['Товары', 'Итог 2026']);
    run(b, 'copySheet', { name: 'Итог 2026' });
    expect(b.wb.sheetNames()).toContain('Итог 2026 (2)');
  });
});

describe('Собрать листы в один', () => {
  const books = () =>
    book({
      Т1: [['Товар', 'Остаток'], ['Чай', 1], [null, null], ['Сыр', 2]],
      Т9: [['Остаток', 'товар ', 'Цена'], ['=1+2', 'Хлеб', 40]],
      Заметка: [[2026]],
    });
  it('столбцы сопоставляются по названию, порядок столбцов листов не важен', () => {
    const b = books();
    const rep = run(b, 'collectSheets', {});
    expect(grid(b.wb, 'Все листы')).toEqual([
      ['Лист', 'Товар', 'Остаток', 'Цена'],
      ['Т1', 'Чай', 1, null],
      ['Т1', 'Сыр', 2, null],
      ['Т9', 'Хлеб', 3, 40],
    ]);
    expect(rep.notes.join()).toContain('Заметка');
    expect(rep.notes.join()).toContain('значениями');
  });
  it('выбранные листы, своё имя, без столбца «Лист»; повторный запуск не затирает первый', () => {
    const b = books();
    run(b, 'collectSheets', { sheets: ['Т1', 'Т9'], to: 'Общий', source: false });
    expect(grid(b.wb, 'Общий')[0]).toEqual(['Товар', 'Остаток', 'Цена']);
    run(b, 'collectSheets', { sheets: ['Т1', 'Т9'], to: 'Общий' });
    expect(b.wb.sheetNames()).toEqual(['Т1', 'Т9', 'Заметка', 'Общий', 'Общий (2)']);
  });
  it('один лист и лист без заголовков — понятная ошибка', () => {
    expect(() => goods().h.execute('', [{ op: 'collectSheets', params: {} }])).toThrow(/хотя бы два/);
    expect(() => books().h.execute('', [{ op: 'collectSheets', params: { sheets: ['Т1', 'Заметка'] } }])).toThrow(/нет строки заголовков/);
  });
  it('одинаковые заголовки внутри листа не склеиваются', () => {
    const b = book({ А: [['Ц', 'Ц'], [1, 2]], Б: [['Ц', 'Ц'], [3, 4]] });
    run(b, 'collectSheets', { source: false });
    expect(grid(b.wb, 'Все листы')).toEqual([['Ц', 'Ц'], [1, 2], [3, 4]]);
  });
});

describe('Разделить столбец', () => {
  const people = () => book({ Л: [['ФИО', 'Сумма', 'Итог'], ['Иванов  Иван Иванович', 5, '=B2*2'], ['Петров Пётр', 6, '=B3*2'], [null, 7, '=B4*2']] });
  it('новые столбцы справа, исходный цел, формулы сдвинулись', () => {
    const b = people();
    run(b, 'splitColumn', { column: 'ФИО', names: ['Фамилия', 'Имя', 'Отчество'] });
    expect(grid(b.wb, 'Л').slice(0, 3)).toEqual([
      ['ФИО', 'Фамилия', 'Имя', 'Отчество', 'Сумма', 'Итог'],
      ['Иванов  Иван Иванович', 'Иванов', 'Иван', 'Иванович', 5, 10],
      ['Петров Пётр', 'Петров', 'Пётр', null, 6, 12],
    ]);
  });
  it('лишние части — целиком в последний столбец; числа числами, «007» текстом', () => {
    expect(splitText('а б в г', ' ', 2)).toEqual(['а', 'б в г']);
    const b = book({ Л: [['Размер'], ['10x2,5'], ['007x3']] });
    run(b, 'splitColumn', { column: 'Размер', separator: 'x' });
    expect(grid(b.wb, 'Л')).toEqual([['Размер', 'Размер 1', 'Размер 2'], ['10x2,5', 10, 2.5], ['007x3', '007', 3]]);
  });
  it('нет разделителя — ничего не меняет', () => {
    const b = goods();
    expect(run(b, 'splitColumn', { column: 'Товар', separator: ';' }).steps[0]).toContain('нет такого разделителя');
    expect(grid(b.wb, 'Товары')[0]).toHaveLength(3);
  });
  it('объединённая шапка над столбцами растягивается', () => {
    const meta = { ...emptyMeta('Л'), merges: [{ r1: 3, c1: 0, r2: 3, c2: 1 }, { r1: 4, c1: 1, r2: 4, c2: 2 }] };
    const b = book({ Л: [['А', 'Б', 'В'], ['1 2', 1, 1], ['3 4', 1, 1], ['x', null, 1], [1, 1, null]] }, { Л: meta });
    run(b, 'splitColumn', { column: 'А' });
    expect(b.wb.meta.get(0)!.merges).toEqual([{ r1: 3, c1: 0, r2: 3, c2: 3 }, { r1: 4, c1: 3, r2: 4, c2: 4 }]);
  });
});

describe('Соединить столбцы', () => {
  it('дата соединяется датой, пустое не даёт лишнего разделителя', () => {
    const cells = new Map([[cellKey(1, 1), { style: { numFmt: 'dd.mm.yyyy' } }]]);
    const b = book({ Л: [['Товар', 'Дата', 'Шт'], ['Чай', 46023, 5], ['Сыр', null, 6]] }, { Л: { ...emptyMeta('Л'), cells } });
    run(b, 'joinColumns', { columns: ['Товар', 'Дата'], separator: ' — ', name: 'Подпись' });
    expect(grid(b.wb, 'Л')).toEqual([['Товар', 'Дата', 'Подпись', 'Шт'], ['Чай', 46023, 'Чай — 01.01.2026', 5], ['Сыр', null, 'Сыр', 6]]);
  });
  it('занятое название столбца — понятная ошибка', () => {
    expect(() => goods().h.execute('', [{ op: 'joinColumns', params: { columns: ['Товар', 'Цена'], name: 'остаток' } }])).toThrow(/уже есть/);
  });
});

it('длинный список: сверху вниз и слева направо', () => {
  const list = () => book({ Л: [['Имя'], ...['а', 'б', 'в', null, 'г', 'д'].map((x) => [x])] });
  const b = list();
  run(b, 'wrapList', { column: 'Имя', parts: 2 });
  expect(grid(b.wb, 'Список')).toEqual([['Имя 1', 'Имя 2'], ['а', 'г'], ['б', 'д'], ['в', null]]);
  const c = list();
  run(c, 'wrapList', { column: 'Имя', parts: 2, order: 'across', to: 'Два' });
  expect(grid(c.wb, 'Два')).toEqual([['Имя 1', 'Имя 2'], ['а', 'б'], ['в', 'г'], ['д', null]]);
});

describe('Столбцы в строки и обратно', () => {
  const wide = () => book({ Л: [['Товар', 'Янв', 'Фев'], ['Чай', 1, 2], ['Сыр', null, 4]] });
  it('туда и обратно — та же таблица', () => {
    const b = wide();
    run(b, 'columnsToRows', { columns: ['Янв', 'Фев'], nameTitle: 'Месяц', valueTitle: 'Шт', to: 'Длинная' });
    expect(grid(b.wb, 'Длинная')).toEqual([['Товар', 'Месяц', 'Шт'], ['Чай', 'Янв', 1], ['Чай', 'Фев', 2], ['Сыр', 'Фев', 4]]);
    run(b, 'rowsToColumns', { sheet: 'Длинная', rows: ['Товар'], column: 'Месяц', values: 'Шт', to: 'Обратно' });
    expect(grid(b.wb, 'Обратно')).toEqual(grid(b.wb, 'Л'));
  });
  it('повторы: числа складываются, тексты перечисляются', () => {
    const b = book({ Л: [['Товар', 'Маг', 'Шт'], ['Чай', 'Т1', 0.1], ['чай', 'Т1', 0.2], ['Чай', 'Т9', 'мало'], ['Чай', 'Т9', 5]] });
    const rep = run(b, 'rowsToColumns', { rows: ['Товар'], column: 'Маг', values: 'Шт' });
    expect(grid(b.wb, 'Строки в столбцах')).toEqual([['Товар', 'Т1', 'Т9'], ['Чай', 0.3, 'мало, 5']]);
    expect(rep.notes.join()).toContain(': 2');
  });
  it('один столбец в двух ролях — ошибка', () => {
    expect(() => wide().h.execute('', [{ op: 'rowsToColumns', params: { rows: ['Товар'], column: 'Товар', values: 'Янв' } }])).toThrow(/дважды/);
  });
});

describe('Одинаковые строки в одну', () => {
  it('складывает выбранное, остальное берёт из первой строки, источник цел', () => {
    const b = book({ Л: [['Товар', 'Цена', 'Шт'], ['Чай', 10, 1], ['Сыр', 5, 2], ['ЧАЙ ', 12, 3], [null, 1, 1], [null, 2, 2]] });
    const rep = run(b, 'combineRows', { key: ['Товар'], sum: ['Шт'] });
    expect(grid(b.wb, 'Без повторов')).toEqual([['Товар', 'Цена', 'Шт'], ['Чай', 10, 4], ['Сыр', 5, 2], [null, 1, 1], [null, 2, 2]]);
    expect(rep.notes.join()).toContain('различались');
    expect(grid(b.wb, 'Л')).toHaveLength(6);
  });
  it('повторов нет — новый лист не создаётся', () => {
    const b = goods();
    expect(run(b, 'combineRows', { key: ['Товар'], sum: ['Остаток'] }).steps[0]).toContain('нечего');
    expect(b.wb.sheetNames()).toHaveLength(1);
  });
});
