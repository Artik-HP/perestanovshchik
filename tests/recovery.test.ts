import { mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { expect, it } from 'vitest';
import { CoreService } from '../src/service/service';

async function fixture() {
  const root = mkdtempSync(join(tmpdir(), 'perest-recovery-'));
  const path = join(root, 'Заказы.xlsx');
  const book = new ExcelJS.Workbook();
  book.addWorksheet('Лист1').addRows([['Цена', 'Кол', 'Итог'], [12, 3, { formula: 'A2*B2' }], [20, 1, { formula: 'A3*B3' }]]);
  await book.xlsx.writeFile(path);
  const service = () => new CoreService(join(root, 'bak'));
  const core = service();
  const d = await core.open(path);
  const move = (column: string) => core.execute(d.docId, {
    label: '', mergePolicy: 'expand', askOverwrite: false,
    calls: [{ op: 'moveColumns', params: { columns: [column], target: 'end' } }],
  });
  return { root, path, service, core, d, move };
}

it('разветвление истории той же длины снова делает книгу несохранённой', async () => {
  const { core, d, move, root } = await fixture();
  await move('Цена');
  expect((await core.save(d.docId, join(root, 'Копия.xlsx'))).dirty).toBe(false);
  expect((await core.undo(d.docId)).dirty).toBe(true);
  expect((await core.redo(d.docId)).dirty).toBe(false);
  await core.undo(d.docId);
  await move('Кол');
  expect((await core.doc(d.docId)).dirty).toBe(true);
});

it('запись хранит снимок на момент начала, а более поздняя правка остаётся несохранённой', async () => {
  const { core, d, move, root } = await fixture();
  const path = join(root, 'Снимок.xlsx');
  const saving = core.save(d.docId, path);
  await Promise.resolve();
  await move('Цена');
  expect((await saving).dirty).toBe(true);
  const book = await new ExcelJS.Workbook().xlsx.readFile(path);
  expect(book.worksheets[0].getCell('A1').value).toBe('Цена');
});

it('сбой создания резерва оставляет исходник побайтно прежним и убирает временный файл', async () => {
  const { root, path } = await fixture();
  const blockingFile = join(root, 'Не папка');
  writeFileSync(blockingFile, 'x');
  const core = new CoreService(blockingFile);
  const d = await core.open(path);
  const original = readFileSync(path);
  await expect(core.save(d.docId, path)).rejects.toMatchObject({ code: 'fileWrite' });
  expect(readFileSync(path)).toEqual(original);
  expect(readdirSync(root).some((name) => name.startsWith('.perest-'))).toBe(false);
});

it('восстанавливает формулы из копии после сбоя, исходник прежний, сохранение убирает копию', async () => {
  const { root, path, service, core, move } = await fixture();
  expect(await core.checkpoint()).toBe(0);
  await move('Цена');
  expect(await core.checkpoint()).toBe(1);
  expect(await core.checkpoint()).toBe(0);
  const restarted = service();
  const [item] = await restarted.recoveryList();
  expect(item).toMatchObject({ name: 'Заказы.xlsx', path });
  const d = await restarted.restoreRecovery(item.id);
  expect(d.dirty).toBe(true);
  expect(await restarted.recoveryList()).toEqual([]);
  const content = await restarted.cellInfo(d.docId, d.sheets[0].id, 1, 1);
  expect(content).toMatchObject({ isFormula: true, text: '=C2*A2' });
  const original = await new ExcelJS.Workbook().xlsx.readFile(path);
  expect(original.worksheets[0].getCell('A1').value).toBe('Цена');
  await restarted.save(d.docId, join(root, 'Восстановлено.xlsx'));
  expect(await service().recoveryList()).toEqual([]);
});

it('обычное закрытие удаляет копию, а второе открытие копии не создаёт вкладку заново', async () => {
  const { service, core, move, d } = await fixture();
  await move('Цена');
  await core.checkpoint();
  const restarted = service();
  const [item] = await restarted.recoveryList();
  const reopened = await restarted.restoreRecovery(item.id);
  expect((await restarted.restoreRecovery(item.id)).docId).toBe(reopened.docId);
  await restarted.close(reopened.docId);
  expect(await service().recoveryList()).toEqual([]);
  await core.close(d.docId);
});

it('просмотр плана и отказ от замены сохраняют повтор существующего действия', async () => {
  const { core, d, move } = await fixture();
  await move('Цена');
  await core.undo(d.docId);
  expect(await core.checkCalls(d.docId, [{ op: 'reverseRows', params: {} }])).toMatchObject({ ok: true });
  expect(await core.execute(d.docId, {
    label: '', mergePolicy: 'ask', askOverwrite: true,
    calls: [{ op: 'copyRange', params: { from: 'A2', to: 'A3' } }],
  })).toEqual({ ok: false, confirm: { overwritten: 1 } });
  expect((await core.doc(d.docId)).canRedo).toBe(true);
  await core.redo(d.docId);
  const headers = async () => (await core.layout(d.docId, d.sheets[0].id)).headers;
  expect(await headers()).toEqual(['Кол', 'Итог', 'Цена']);
  await core.undo(d.docId);
  expect(await headers()).toEqual(['Цена', 'Кол', 'Итог']);
});
