// Учебный файл Демо.xlsx: в нём есть всё, что обещает ТЗ, и примеры из ИНСТРУКЦИЯ.md
// работают на нём именно так, как там написано.
import { copyFileSync, mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { beforeEach, describe, expect, it } from 'vitest';
import type { Workbook } from '../src/core/workbook';
import { CoreService } from '../src/service/service';
import { at } from './helpers';

const DEMO = join('resources', 'demo', 'Демо.xlsx');
const dir = mkdtempSync(join(tmpdir(), 'perest-demo-'));

let svc: CoreService;
let docId: string;
let wb: Workbook;
const sheet = (name: string) => wb.sheetId(name);
const headers = (name: string) => wb.headers(sheet(name));
const val = (name: string, a1: string) => wb.hf.getCellValue(at(wb, name, a1));
const fx = (name: string, a1: string) => wb.hf.getCellFormula(at(wb, name, a1));
const run = (name: string, text: string) => svc.command(docId, { sheet: sheet(name), text });

beforeEach(async () => {
  const copy = join(dir, `Демо-${Math.random().toString(36).slice(2)}.xlsx`);
  copyFileSync(DEMO, copy);
  svc = new CoreService(join(dir, 'Резервные копии'), join(dir, 'r.json'));
  docId = (await svc.open(copy)).docId;
  wb = (svc as unknown as { docs: Map<string, { wb: Workbook }> }).docs.get(docId)!.wb;
});

describe('Демо.xlsx', () => {
  it('содержит листы, формулы (и между листами), объединение, выпадающий список и условное форматирование', async () => {
    expect(wb.sheetNames()).toEqual(['Заказы', 'Итоги', 'Склад']);
    expect(headers('Заказы')).toEqual(['Дата', 'Клиент', 'Товар', 'Цена', 'Количество', 'Сумма', 'Статус', 'Комментарий']);
    expect(fx('Заказы', 'F2')).toBe('=D2*E2');
    expect(val('Итоги', 'B3')).toBe(12);
    expect(val('Итоги', 'B4')).toBe(63090);
    expect(val('Итоги', 'B5')).toBe(19740);
    const m = wb.meta.get(sheet('Итоги'))!;
    expect(m.merges).toEqual([{ r1: 0, c1: 0, r2: 0, c2: 2 }]);
    const orders = wb.meta.get(sheet('Заказы'))!;
    expect(orders.validations.length + [...orders.cells.values()].filter((c) => c.validation).length).toBeGreaterThan(0);
    expect(orders.condFormats.length).toBe(1);

    // После сохранения программой выпадающий список и условное форматирование на месте.
    const saved = join(dir, 'Сохранено.xlsx');
    await svc.save(docId, saved);
    const b = new ExcelJS.Workbook();
    await b.xlsx.readFile(saved);
    const ws = b.getWorksheet('Заказы')!;
    expect(ws.getCell('G2').dataValidation?.type).toBe('list');
    expect((ws as unknown as { conditionalFormattings: unknown[] }).conditionalFormattings.length).toBe(1);
    expect(b.getWorksheet('Итоги')!.getCell('A1').isMerged).toBe(true);
  });

  it('пример инструкции: «переместить столбец Сумма после Цена» — итоги на другом листе не меняются', async () => {
    const r = await run('Заказы', 'переместить столбец Сумма после Цена');
    expect(r.ok).toBe(true);
    expect(headers('Заказы')).toEqual(['Дата', 'Клиент', 'Товар', 'Цена', 'Сумма', 'Количество', 'Статус', 'Комментарий']);
    expect(fx('Итоги', 'B4')).toBe("=SUM('Заказы'!E2:E13)");
    expect(val('Итоги', 'B4')).toBe(63090);
    expect(fx('Заказы', 'E2')).toBe('=D2*F2');
  });

  it('примеры инструкции со столбцами и строками', async () => {
    expect((await run('Заказы', 'столбец H перед A')).ok).toBe(true);
    expect(headers('Заказы')[0]).toBe('Комментарий');
    expect((await run('Заказы', 'поменяй Клиент и Товар местами')).ok).toBe(true);
    expect(headers('Заказы').slice(2, 4)).toEqual(['Товар', 'Клиент']);
    expect((await run('Заказы', 'отсортируй по Дате по убыванию')).ok).toBe(true);
    expect(val('Заказы', 'D2')).toBe('Омега'); // 12 ноября — самый свежий заказ; Клиент теперь в D
    expect((await run('Заказы', 'столбцы по алфавиту')).ok).toBe(true);
    expect(headers('Заказы')).toEqual(['Дата', 'Клиент', 'Количество', 'Комментарий', 'Статус', 'Сумма', 'Товар', 'Цена']);
    expect(val('Итоги', 'B4')).toBe(63090);
  });

  it('ограничение из инструкции: строки, вынесенные за конец диапазона формулы, выпадают из неё (как в Excel)', async () => {
    expect((await run('Заказы', 'строки 2-4 в конец')).ok).toBe(true);
    // Как в Excel: перенос строк = удаление и вставка; вставка сразу под диапазоном его не расширяет.
    expect(fx('Итоги', 'B4')).toBe("=SUM('Заказы'!F2:F10)");
    expect((await svc.undo(docId)).canUndo).toBe(false);
    expect(fx('Итоги', 'B4')).toBe("=SUM('Заказы'!F2:F13)");
  });

  it('пример инструкции: «строки где Статус = оплачен на лист Оплачено»', async () => {
    const r = await run('Заказы', 'строки где Статус = оплачен на лист Оплачено');
    expect(r.ok).toBe(true);
    expect(wb.sheetNames()).toContain('Оплачено');
    expect(wb.size(sheet('Оплачено')).rows).toBe(5); // заголовок + 4 оплаченных заказа
    expect(wb.size(sheet('Заказы')).rows).toBe(9);
  });

  it('пример инструкции на листе «Склад»: нулевой остаток — в «Архив»; «Цену» программа уточняет', async () => {
    expect((await run('Склад', 'строки где Остаток = 0 на лист Архив')).ok).toBe(true);
    expect(wb.size(sheet('Архив')).rows).toBe(3);
    const r = await run('Склад', 'Цену в конец');
    expect(r).toMatchObject({ ok: false, kind: 'error', error: { code: 'columnNotFoundSimilar' } });
  });

  it('ручное перемещение столбца через объединённую ячейку «Итоги» не проходит молча', async () => {
    const r = await svc.execute(docId, {
      label: '',
      calls: [{ op: 'moveColumns', params: { sheet: 'Итоги', columns: ['#B'], target: 'end' } }],
      mergePolicy: 'ask',
      askOverwrite: true,
    });
    expect(r.ok).toBe(false);
    expect(val('Итоги', 'B4')).toBe(63090);
  });

  it('примеры меню «Расстановка» и команд о расстановке из инструкции', async () => {
    expect((await run('Заказы', 'раздай строки по очереди на 3 листа')).ok).toBe(true);
    expect(wb.sheetNames().filter((n) => /^Часть/.test(n)).map((n) => wb.size(sheet(n)).rows)).toEqual([5, 5, 5]);
    await svc.undo(docId);
    expect((await run('Заказы', 'распредели заказы между Аня, Борис и Вера')).ok).toBe(true);
    expect(wb.sheetNames()).toEqual(expect.arrayContaining(['Аня', 'Борис', 'Вера']));
    await svc.undo(docId);
    expect((await run('Заказы', 'добавь итоги по Клиенту, сложив Сумму')).ok).toBe(true);
    const last = wb.size(sheet('С итогами')).rows;
    expect([val('С итогами', `B${last}`), val('С итогами', `F${last}`)]).toEqual(['Всего', 63090]);
    await svc.undo(docId);
    expect((await run('Заказы', 'средняя цена по клиенту')).ok).toBe(true);
    await svc.undo(docId);
    expect(wb.sheetNames()).toEqual(['Заказы', 'Итоги', 'Склад']);
  });
});
