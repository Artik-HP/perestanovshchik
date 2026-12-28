// Свои слова на настоящем файле: команда целиком, от фразы до ячеек, и одна отмена.
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { beforeEach, describe, expect, it } from 'vitest';
import { CoreService } from '../src/service/service';
import type { DocInfo } from '../src/service/types';

const dir = mkdtempSync(join(tmpdir(), 'perest-words-'));
let n = 0;
let svc: CoreService;
let doc: DocInfo;

const ROWS: unknown[][] = [
  ['Артикул', 'Товар', 'Цена', 'Остаток', 'Статус', 'Магазин'],
  ['A1', 'Молоко 3,2%', 45, 0, 'Оплачен', 'Т1'],
  ['A2', 'Сыр', 600, 4, 'в работе', 'Т9'],
  ['A3', 'Хлеб', 20, 12, 'Оплачен', 'Т1'],
  ['A2', 'Сыр', 600, 6, 'новый', 'Т1'],
];

beforeEach(async () => {
  svc = new CoreService(join(dir, `b${++n}`), join(dir, `r${n}.json`));
  const b = new ExcelJS.Workbook();
  b.addWorksheet('Товары').addRows(ROWS);
  const path = join(dir, `${n}.xlsx`);
  await b.xlsx.writeFile(path);
  doc = await svc.open(path);
});

const wb = () => (svc as unknown as { docs: Map<string, { wb: import('../src/core/workbook').Workbook }> }).docs.get(doc.docId)!.wb;
const col = (sheet: string, c: number) => {
  const id = wb().sheetId(sheet);
  return Array.from({ length: wb().size(id).rows }, (_, r) => wb().value(id, r, c)).filter((v) => v !== null && v !== undefined && v !== '');
};
const say = (text: string) => svc.command(doc.docId, { sheet: doc.sheets[0].id, text });

describe('Свои слова: от фразы до ячеек', () => {
  it.each<[string, string, number, unknown[]]>([
    ['оплаченные на лист Архив', 'Архив', 1, ['Товар', 'Молоко 3,2%', 'Хлеб']],
    ['строки со статусом оплаченные на лист Архив', 'Архив', 0, ['Артикул', 'A1', 'A3']],
    ['молоко на лист Молочка', 'Молочка', 1, ['Товар', 'Молоко 3,2%']],
    ['найди сыр и скопируй на лист Сыры', 'Сыры', 1, ['Товар', 'Сыр', 'Сыр']],
    ['закончившиеся товары на лист Заказать', 'Заказать', 0, ['Артикул', 'A1']],
    ['всё, что дороже 500, на лист Дорогие', 'Дорогие', 2, ['Цена', 600, 600]],
    ['у кого остаток меньше пяти на лист Мало', 'Мало', 3, ['Остаток', 0, 4]],
    ['самый дешевый товар на лист Акция', 'Акция', 1, ['Товар', 'Хлеб']],
    ['пусть цена стоит первой', 'Товары', 0, ['Цена', 45, 600, 20, 600]],
    ['отсортеруй по стоимости от дешевых к дорогим', 'Товары', 2, ['Цена', 20, 45, 600, 600]],
    ['поставь хлеб перед молоком', 'Товары', 1, ['Товар', 'Хлеб', 'Молоко 3,2%', 'Сыр', 'Сыр']],
    ['строки от сыра до хлеба на лист Середина', 'Середина', 0, ['Артикул', 'A2', 'A3']],
    ['раздай строки поровну на два листа', 'Часть 2', 0, ['Артикул', 'A2', 'A2']],
    ['распредели товары между Аней и Борисом', 'Борис', 1, ['Товар', 'Сыр', 'Сыр']],
    ['оплаченные после строки 3', 'Товары', 0, ['Артикул', 'A2', 'A1', 'A3', 'A2']],
    ['чередуй строки по статусу', 'Товары', 4, ['Статус', 'Оплачен', 'в работе', 'новый', 'Оплачен']],
    ['средняя цена по магазину', 'Без повторов', 2, ['Цена', 221.66666667, 600]],
    ['добавь итоги по магазину', 'С итогами', 3, ['Остаток', 0, 12, 6, 18, 4, 4, 22]],
    ['собери товары в одну ячейку по магазину', 'Без повторов', 1, ['Товар', 'Молоко 3,2%, Хлеб, Сыр', 'Сыр']],
    ['сдвинь значения остатка вниз на 1', 'Товары', 3, ['Остаток', 0, 4, 12, 6]],
  ])('«%s»', async (text, sheet, c, expected) => {
    const r = await say(text);
    expect(r.ok ? 'ok' : JSON.stringify(r)).toBe('ok');
    expect(col(sheet, c)).toEqual(expected);
    await svc.undo(doc.docId);
    expect(wb().order).toHaveLength(1);
    expect(col('Товары', 0)).toEqual(['Артикул', 'A1', 'A2', 'A3', 'A2']);
  });

  it('слова, которого нет в таблице, нет и в командах', async () => {
    expect(await say('отменённые на лист Архив')).toMatchObject({ ok: false });
    expect(wb().order).toHaveLength(1);
  });

  it('несколько действий своими словами — одна отмена', async () => {
    const r = await say('объедини одинаковые товары, сложив остаток; оплаченные вниз');
    expect(r.ok ? 'ok' : JSON.stringify(r)).toBe('ok');
    expect(wb().order).toHaveLength(2);
    expect(col('Товары', 4)).toEqual(['Статус', 'в работе', 'новый', 'Оплачен', 'Оплачен']);
    await svc.undo(doc.docId);
    expect(wb().order).toHaveLength(1);
    expect(col('Товары', 4)).toEqual(['Статус', 'Оплачен', 'в работе', 'Оплачен', 'новый']);
  });
});
