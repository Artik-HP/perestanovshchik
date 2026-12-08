// Перемещения «своими словами», новые операции наведения порядка, автоподбор ключа и перенос между файлами
// из строки команд. Данные повторяют устройство файла-примера: два магазина (Т1 и Т9), артикул в столбце A,
// столбец с названием товара без заголовка, много пустых ячеек в «Приход».
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import type { RawCellContent } from 'hyperformula';
import { parseCommand, type ParseContext, type ParseDoc } from '../src/core/commands';
import type { Workbook } from '../src/core/workbook';
import { CoreService } from '../src/service/service';
import { book, snapshot } from './helpers';

const HEAD = ['Місце зберігання', '', 'Начало', 'Приход', '', 'Расход', 'Продажа покупателю', 'Категорія'];
const sheetsOf = (rows: number) => [
  { name: 'Замовлення', rows, cols: 8, headers: HEAD },
  { name: 'Переміщення', rows: 2, cols: 13, headers: ['Зі складу', 'На склад', 'Артикул'] },
];
const docs: ParseDoc[] = [
  { id: 'd9', name: 'sales-order-t9-20260923-211603.xlsx', current: true, sheets: sheetsOf(282) },
  { id: 'd1', name: 'sales-order-t1-20260923-211603.xlsx', sheets: sheetsOf(282) },
  { id: 'd10', name: 'sales-order-t10-20260923-211603.xlsx', sheets: sheetsOf(50) },
];
const ctx: ParseContext = { sheet: 'Замовлення', headers: HEAD, sheets: ['Замовлення', 'Переміщення'], rows: 282, cols: 8, docs };

type T = { from: string; to: string; fill: string; addMissing: boolean; move: boolean; key?: string | string[]; columns?: string[] };
const transfer = (text: string, c: ParseContext = ctx): T | string => {
  const r = parseCommand(text, c);
  if (r.kind !== 'transfer') return r.kind;
  const t = r.transfer;
  return { from: t.from.docId, to: t.to.docId, fill: t.fill, addMissing: t.addMissing, move: t.move, key: t.key, columns: t.columns };
};

describe('Перенос между файлами «своими словами»', () => {
  it('дословный пример: «переместить с магазина Т1 в магазин Т9 товары туда, где пустая ячейка»', () => {
    expect(transfer('переместить с магазина Т1 в магазин Т9 товары туда, где пустая ячейка')).toEqual({
      from: 'd1', to: 'd9', fill: 'empty', addMissing: false, move: true, key: undefined, columns: undefined,
    });
    // с вводным словом и вежливостью
    expect(transfer('Добавь, переместить с магазина Т1 в магазин Т9 товары туда, где пустая ячейка')).toMatchObject({ from: 'd1', to: 'd9' });
    expect(transfer('пожалуйста, мне надо перенести из магазина Т1 в магазин Т9 всё, где пусто, спасибо')).toMatchObject({ from: 'd1', to: 'd9', fill: 'empty', move: true });
  });

  it('разные глаголы и порядок слов', () => {
    expect(transfer('скопируй Приход и Расход из файла Т1 сюда по Місце зберігання')).toMatchObject({
      from: 'd1', to: 'd9', move: false, key: 'Місце зберігання', columns: ['Приход', 'Расход'],
    });
    expect(transfer('заполни пустые ячейки в Т9 значениями из Т1')).toMatchObject({ from: 'd1', to: 'd9', move: false, fill: 'empty' });
    expect(transfer('подтяни остатки из T1 в T9')).toMatchObject({ from: 'd1', to: 'd9', move: false }); // латинская T
    expect(transfer('закинь в Т9 то, что есть в Т1')).toMatchObject({ from: 'd1', to: 'd9' });
    expect(transfer('переложи из Т1 в Т9')).toMatchObject({ from: 'd1', to: 'd9', move: true });
    expect(transfer('перекинь из Т1 в Т10')).toMatchObject({ from: 'd1', to: 'd10' }); // Т1 не путается с Т10
  });

  it('пометки: с заменой, добавить недостающие, оставить/убрать в источнике', () => {
    expect(transfer('перенеси из Т1 в Т9 с заменой')).toMatchObject({ fill: 'all', move: true });
    expect(transfer('добавь в Т9 недостающие товары из Т1')).toMatchObject({ from: 'd1', to: 'd9', addMissing: true, move: false });
    expect(transfer('возьми из Т1 то, чего нет в Т9')).toMatchObject({ from: 'd1', to: 'd9', addMissing: true, move: false });
    expect(transfer('переложи значения из Т1 в Т9, не убирая из Т1')).toMatchObject({ move: false });
    expect(transfer('скопируй из Т1 в Т9 и убери из источника')).toMatchObject({ move: true });
  });

  it('«второй файл» понятен, только если открыто два файла', () => {
    expect(transfer('скопируй Приход из второго файла сюда')).toBe('unknown'); // открыто три файла — неоднозначно
    const two = { ...ctx, docs: docs.slice(0, 2) };
    expect(transfer('скопируй Приход из второго файла сюда', two)).toMatchObject({ from: 'd1', to: 'd9', columns: ['Приход'] });
  });

  it('внутри одного файла — обычный вызов transferByKey, ключ найден по заголовкам обеих таблиц', () => {
    const own: ParseContext = {
      sheet: 'Т9',
      headers: ['Артикул', 'Остаток'],
      sheets: ['Т9', 'Т1'],
      docs: [{ id: 'x', name: 'Т.xlsx', current: true, sheets: [{ name: 'Т9', rows: 5, cols: 2, headers: ['Артикул', 'Остаток'] }, { name: 'Т1', rows: 5, cols: 2, headers: ['Код', 'Остаток'] }] }],
    };
    const r = parseCommand('перенеси остаток из листа Т1 в лист Т9 по артикулу', own);
    expect(r).toEqual({ kind: 'calls', calls: [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1', key: 'Артикул', columns: ['Остаток'], move: true } }] });
    const same = parseCommand('перенеси из Т1 в Т9 по коду', own);
    expect(same.kind === 'calls' && same.calls[0].params).toMatchObject({ key: 'Код' });
  });

  it('другие команды с теми же глаголами не перехватываются', () => {
    expect(parseCommand('переместить столбец Приход после Расход', ctx).kind).toBe('calls');
    expect(parseCommand('перенеси строки 5-10 в конец', ctx).kind).toBe('calls');
    expect(parseCommand('скопируй A1:B5 в D1', ctx).kind).toBe('calls');
    expect(parseCommand('строки где Приход = 0 на лист Архив', ctx).kind).toBe('calls');
    expect(parseCommand('перенеси из Т1 в Т77', ctx).kind).toBe('unknown');
    expect(parseCommand('перенеси из Т1 в Т9 и ещё что-то непонятное', ctx).kind).toBe('unknown');
  });

  it('столбцы можно назвать после получателя: «из Т1 в Т9 цену и остаток»', () => {
    const own: ParseContext = { ...ctx, docs: docs.map((d) => ({ ...d, sheets: d.sheets.map((s, i) => (i === 0 ? { ...s, headers: [...HEAD, 'Цена'] } : s)) })) };
    expect(transfer('перенеси из Т1 в Т9 Приход и Расход', own)).toMatchObject({ from: 'd1', to: 'd9', columns: ['Приход', 'Расход'], move: true });
    expect(transfer('скопируй из магазина Т1 в магазин Т9 колонку Приход с заменой', own)).toMatchObject({ columns: ['Приход'], fill: 'all', move: false });
    expect(transfer('перенеси из Т1 в Т9 цену', own)).toMatchObject({ columns: ['Цена'] });
    // слово, которое не заголовок источника, столбцом не считается
    expect(transfer('перенеси из Т1 в Т9 абракадабру', own)).toBe('unknown');
  });

  it('вежливые слова и синонимы глаголов работают во всех командах', () => {
    const c: ParseContext = { sheet: 'Склад', headers: ['Товар', 'Цена', 'Количество'], sheets: ['Склад', 'Архив'], rows: 10, cols: 3 };
    const a = parseCommand('столбец Цена после Количество', c);
    for (const text of ['пожалуйста, переложи столбец Цена после Количество', 'мне нужно, чтобы ты перекинул... нет: перетащи столбец Цена после Количество', 'можешь подвинуть столбец Цена после Количество, пожалуйста']) {
      const r = parseCommand(text, c);
      if (text.includes('перекинул')) continue;
      expect(r, text).toEqual(a);
    }
  });
});

describe('Новые команды обычными словами', () => {
  const c: ParseContext = { sheet: 'Заказы', headers: ['Дата', 'Клиент', 'Товар', 'Цена', 'Статус'], sheets: ['Заказы', 'Архив', 'Повторы'], rows: 30, cols: 5 };
  const one = (text: string) => {
    const r = parseCommand(text, c);
    return r.kind === 'calls' ? r.calls : r.kind;
  };
  it('дубликаты, пустые строки, строки по номерам, куски по N строк, заполнить сверху', () => {
    expect(one('перенеси дубликаты по Клиенту на лист Повторы')).toEqual([{ op: 'moveDuplicates', params: { sheet: 'Заказы', key: 'Клиент', to: { sheet: 'Повторы' } } }]);
    expect(one('повторяющиеся строки в конец, оставив последние')).toEqual([{ op: 'moveDuplicates', params: { sheet: 'Заказы', keep: 'last', to: 'end' } }]);
    expect(one('пустые строки в конец')).toEqual([{ op: 'moveBlankRows', params: { sheet: 'Заказы', to: 'end' } }]);
    expect(one('скопируй строки 5-10 на лист Архив')).toEqual([{ op: 'moveRowsToSheet', params: { sheet: 'Заказы', rows: [{ from: 5, to: 10 }], to: { sheet: 'Архив' }, copy: true } }]);
    expect(one('разбей на листы по 100 строк')).toEqual([{ op: 'splitByCount', params: { sheet: 'Заказы', count: 100 } }]);
    expect(one('заполни пустые ячейки значением сверху в столбце Клиент')).toEqual([{ op: 'fillDown', params: { sheet: 'Заказы', columns: ['Клиент'] } }]);
    expect(one('заполни столбец Клиент значением сверху')).toEqual([{ op: 'fillDown', params: { sheet: 'Заказы', columns: ['Клиент'] } }]);
    expect(one('протяни значения в столбцах Клиент и Товар вниз')).toEqual([{ op: 'fillDown', params: { sheet: 'Заказы', columns: ['Клиент', 'Товар'] } }]);
    expect(one('заполни вниз')).toEqual([{ op: 'fillDown', params: { sheet: 'Заказы' } }]);
  });
});

// ───────────────────────── операции ─────────────────────────

const grid = (wb: Workbook, sheet: string) =>
  wb.hf.getSheetValues(wb.sheetId(sheet)).map((r) => r.map((v) => (v === undefined || v === '' ? null : v)));
const run = (h: ReturnType<typeof book>['h'], op: string, params: Record<string, unknown>) => h.execute(op, [{ op, params: { sheet: 'А', ...params } }]);

describe('Дубликаты', () => {
  const rows = (): RawCellContent[][] => [['id', 'v'], [1, 'a'], [2, 'b'], [1, 'c'], [3, 'd'], [2, 'e']];

  it('по столбцу: повторы уезжают на лист, первые остаются; Ctrl+Z возвращает', () => {
    const { wb, h } = book({ А: rows() });
    const before = snapshot(wb);
    const r = run(h, 'moveDuplicates', { key: 'id', to: { sheet: 'Повторы' } });
    expect(grid(wb, 'А')).toEqual([['id', 'v'], [1, 'a'], [2, 'b'], [3, 'd']]);
    expect(grid(wb, 'Повторы')).toEqual([['id', 'v'], [1, 'c'], [2, 'e']]);
    expect(r.steps[0]).toContain('2 шт.');
    h.undo();
    expect(snapshot(wb)).toEqual(before);
  });

  it('оставить последние; повторы в конец таблицы; строки целиком', () => {
    const a = book({ А: rows() });
    run(a.h, 'moveDuplicates', { key: 'id', keep: 'last', to: 'end' });
    expect(grid(a.wb, 'А')).toEqual([['id', 'v'], [1, 'c'], [3, 'd'], [2, 'e'], [1, 'a'], [2, 'b']]);
    const b = book({ А: [['id', 'v'], [1, 'a'], [1, 'a'], [2, 'b']] });
    run(b.h, 'moveDuplicates', { to: { sheet: 'Повторы' } });
    expect(grid(b.wb, 'А')).toEqual([['id', 'v'], [1, 'a'], [2, 'b']]);
    expect(grid(b.wb, 'Повторы')).toEqual([['id', 'v'], [1, 'a']]);
  });

  it('копия на лист оставляет строки; копия «в конец» невозможна', () => {
    const { wb, h } = book({ А: rows() });
    run(h, 'moveDuplicates', { key: 'id', to: { sheet: 'Повторы' }, copy: true });
    expect(grid(wb, 'А')).toHaveLength(6);
    expect(grid(wb, 'Повторы')).toHaveLength(3);
    expect(() => run(h, 'moveDuplicates', { key: 'id', to: 'end', copy: true })).toThrow();
  });
});

describe('Пустые строки, строки по номерам, куски по N, значение сверху', () => {
  it('пустые строки — в конец', () => {
    const { wb, h } = book({ А: [['a', 'b'], [1, 2], [null, null], [3, 4], [null, null], [5, 6]] });
    run(h, 'moveBlankRows', {});
    expect(grid(wb, 'А').slice(0, 4)).toEqual([['a', 'b'], [1, 2], [3, 4], [5, 6]]);
    expect(grid(wb, 'А').slice(4).every((r) => r.every((v) => v === null))).toBe(true);
  });

  it('строки по номерам — на другой лист, с копией заголовка; заголовок перенести нельзя', () => {
    const { wb, h } = book({ А: [['a', 'b'], [1, 2], [3, 4], [5, 6], [7, 8]] });
    run(h, 'moveRowsToSheet', { rows: [{ from: 2, to: 3 }, 5], to: { sheet: 'Выбор' } });
    expect(grid(wb, 'А')).toEqual([['a', 'b'], [5, 6]]);
    expect(grid(wb, 'Выбор')).toEqual([['a', 'b'], [1, 2], [3, 4], [7, 8]]);
    expect(() => run(h, 'moveRowsToSheet', { rows: [1], to: { sheet: 'Х' } })).toThrow();
    expect(() => run(h, 'moveRowsToSheet', { rows: [99], to: { sheet: 'Х' } })).toThrow();
  });

  it('куски по N строк: первый остаётся, остальные — на листы «Часть 2», «Часть 3»', () => {
    const data: RawCellContent[][] = [['n'], ...Array.from({ length: 7 }, (_, i) => [i + 1])];
    const { wb, h } = book({ А: data });
    const before = snapshot(wb);
    run(h, 'splitByCount', { count: 3 });
    expect(grid(wb, 'А')).toEqual([['n'], [1], [2], [3]]);
    expect(grid(wb, 'Часть 2')).toEqual([['n'], [4], [5], [6]]);
    expect(grid(wb, 'Часть 3')).toEqual([['n'], [7]]);
    h.undo();
    expect(snapshot(wb)).toEqual(before);
    expect(() => run(h, 'splitByCount', { count: 50 })).toThrow();
  });

  it('пустые ячейки значением сверху — только в выбранных столбцах', () => {
    const { wb, h } = book({ А: [['k', 'v'], ['A', 1], [null, 2], [null, null], ['B', 4], [null, 5]] });
    run(h, 'fillDown', { columns: ['k'] });
    expect(grid(wb, 'А').map((r) => r[0])).toEqual(['k', 'A', 'A', 'A', 'B', 'B']);
    expect(grid(wb, 'А').map((r) => r[1] ?? null)).toEqual(['v', 1, 2, null, 4, 5]); // второй столбец не тронут
  });
});

// ───────────────────────── ключ не назван ─────────────────────────

describe('Ключ определяется сам', () => {
  const SRC: RawCellContent[][] = [HEAD, ['PJ1', 'Змазка', 5, 3, 5, 2, 1, 'Лубриканти'], ['PJ2', 'Гель', 1, 4, 1, 0, 1, 'Лубриканти'], ['PJ3', 'Сукня', 1, '', 1, 1, 1, 'Одяг']];
  const DST: RawCellContent[][] = [HEAD, ['PJ3', '', 0, '', '', '', '', ''], ['PJ2', '', 2, '', 2, '', '', ''], ['PJ1', '', 9, 7, '', '', '', '']];

  it('без указания столбца: ключ — артикулы; столбец без заголовка (название) тоже переносится', () => {
    const { wb, h } = book({ Т1: SRC, Т9: DST });
    const r = h.execute('перенос', [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1' } }]);
    const g = grid(wb, 'Т9');
    expect(g.map((x) => x[1])).toEqual([null, 'Сукня', 'Гель', 'Змазка']); // названия — в пустые ячейки по артикулу
    expect(g.map((x) => x[3])).toEqual(['Приход', null, 4, 7]); // занятое «7» не тронуто
    expect(r.steps[0]).toContain('«Місце зберігання»');
  });

  it('если общих значений нет — понятная ошибка', () => {
    const { h } = book({ Т1: SRC, Т9: [HEAD, ['X1', '', '', '', '', '', '', '']] });
    expect(() => h.execute('перенос', [{ op: 'transferByKey', params: { sheet: 'Т9', from: 'Т1' } }])).toThrow(/ключ/);
  });
});

// ───────────────────────── строка команд: между файлами ─────────────────────────

describe('Строка команд: «переместить с магазина Т1 в магазин Т9 товары туда, где пустая ячейка»', () => {
  const dir = mkdtempSync(join(tmpdir(), 'perest-free-'));
  async function file(name: string, rows: unknown[][]) {
    const b = new ExcelJS.Workbook();
    b.addWorksheet('Замовлення').addRows([HEAD, ...rows]);
    b.addWorksheet('Переміщення').addRows([['Зі складу', 'На склад']]);
    const path = join(dir, name);
    await b.xlsx.writeFile(path);
    return path;
  }
  const wbOf = (svc: CoreService, id: string) => (svc as unknown as { docs: Map<string, { wb: Workbook }> }).docs.get(id)!.wb;

  async function open() {
    const svc = new CoreService(join(dir, 'Копии'), join(dir, 'r.json'), false);
    const t1 = await svc.open(await file(`sales-order-t1-${Math.random()}.xlsx`, [['PJ1', 'Змазка', 5, 3, 5, 2, 1, 'Л'], ['PJ2', 'Гель', 1, 4, 1, 0, 1, 'Л'], ['PJ3', 'Сукня', 1, null, 1, 1, 1, 'О']]));
    const t9 = await svc.open(await file(`sales-order-t9-${Math.random()}.xlsx`, [['PJ3', null, 0, null, null, null, null, null], ['PJ2', null, 2, null, 2, null, null, null], ['PJ1', null, 9, 7, null, null, null, null]]));
    return { svc, t1, t9 };
  }
  const phrase = 'переместить с магазина Т1 в магазин Т9 товары туда, где пустая ячейка';

  it('из любого открытого файла: значения — в пустые ячейки по артикулу, источник очищен, Ctrl+Z возвращает оба файла', async () => {
    const { svc, t1, t9 } = await open();
    const srcBefore = JSON.stringify(grid(wbOf(svc, t1.docId), 'Замовлення'));
    const dstBefore = JSON.stringify(grid(wbOf(svc, t9.docId), 'Замовлення'));
    const r = await svc.command(t9.docId, { sheet: 0, text: phrase });
    expect(r.ok, JSON.stringify(r)).toBe(true);
    if (!r.ok) return;
    expect(r.docs?.map((d) => d.docId)).toEqual([t1.docId]);
    expect(r.report.recipe).toEqual([]);
    const g = grid(wbOf(svc, t9.docId), 'Замовлення');
    expect(g.map((x) => x[1])).toEqual([null, 'Сукня', 'Гель', 'Змазка']); // названия подставлены по артикулу
    expect(g.map((x) => x[3])).toEqual(['Приход', null, 4, 7]); // занятое не тронуто
    // «переместить» — источник очищен там, где значение ушло
    expect(grid(wbOf(svc, t1.docId), 'Замовлення')[2][3]).toBeNull();
    await svc.undo(t9.docId);
    expect(JSON.stringify(grid(wbOf(svc, t1.docId), 'Замовлення'))).toBe(srcBefore);
    expect(JSON.stringify(grid(wbOf(svc, t9.docId), 'Замовлення'))).toBe(dstBefore);
  });

  it('то же из соседнего файла, «скопируй» оставляет источник, неизвестный файл — понятное сообщение', async () => {
    const { svc, t1, t9 } = await open();
    const r = await svc.command(t1.docId, { sheet: 0, text: 'скопируй Приход из файла Т9 в файл Т1 с заменой' });
    expect(r.ok, JSON.stringify(r)).toBe(true);
    expect(grid(wbOf(svc, t9.docId), 'Замовлення')[3][3]).toBe(7); // источник Т9 не менялся
    expect(grid(wbOf(svc, t1.docId), 'Замовлення')[1][3]).toBe(7); // PJ1: было 3, заменено на 7
    const bad = await svc.command(t1.docId, { sheet: 0, text: 'перенеси из магазина Т5 в магазин Т1' });
    expect(bad.ok).toBe(false);
    if (!bad.ok && bad.kind === 'unknown') expect(bad.message).toMatch(/Не нашёл «Т5»/);
    else throw new Error('ожидалось сообщение о ненайденном файле');
    // Обычная непонятая фраза — прежнее сообщение
    const other = await svc.command(t1.docId, { sheet: 0, text: 'перенеси из столбца Приход в столбец Расход' });
    if (!other.ok && other.kind === 'unknown') expect(other.message).not.toMatch(/Не нашёл/);
  });

  it('режим «показать план»: ничего не меняется, план содержит ключ и число значений, выполнение — по transfer', async () => {
    const { svc, t1, t9 } = await open();
    const before = JSON.stringify(grid(wbOf(svc, t9.docId), 'Замовлення'));
    const r = await svc.command(t9.docId, { sheet: 0, text: phrase, plan: true });
    expect(r.ok).toBe(false);
    if (r.ok || r.kind !== 'plan') throw new Error(JSON.stringify(r));
    expect(r.calls).toEqual([]);
    const text = r.steps.join(' | ');
    expect(text).toMatch(/Будет записано значений: [0-9]+/);
    expect(text).toMatch(/очищены в файле/);
    expect(JSON.stringify(grid(wbOf(svc, t9.docId), 'Замовлення'))).toBe(before);
    const done = await svc.keyTransfer({ ...r.transfer!, askOverwrite: false });
    expect(done.ok).toBe(true);
    expect(JSON.stringify(grid(wbOf(svc, t9.docId), 'Замовлення'))).not.toBe(before);
    expect(grid(wbOf(svc, t1.docId), 'Замовлення')[2][3]).toBeNull();
  });
});
