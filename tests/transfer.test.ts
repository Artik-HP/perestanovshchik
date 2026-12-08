// Перенос между файлами («Два файла рядом»), лист в другой файл, «в новый файл» и связанная отмена.
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { beforeEach, describe, expect, it } from 'vitest';
import { CoreService } from '../src/service/service';
import type { DocInfo, TransferOptions, TransferResult } from '../src/service/types';

const dir = mkdtempSync(join(tmpdir(), 'perest-transfer-'));

async function xlsx(name: string, sheets: Record<string, unknown[][]>): Promise<string> {
  const b = new ExcelJS.Workbook();
  for (const [sn, rows] of Object.entries(sheets)) b.addWorksheet(sn).addRows(rows);
  const path = join(dir, name);
  await b.xlsx.writeFile(path);
  return path;
}

let svc: CoreService;
let A: DocInfo;
let B: DocInfo;

/** Содержимое листа: формулы как текст, остальное — значения. */
function grid(docId: string, sheet = 0): unknown[][] {
  const d = (svc as unknown as { docs: Map<string, { wb: import('../src/core/workbook').Workbook }> }).docs.get(docId)!;
  const id = d.wb.order[sheet];
  return d.wb.hf.getSheetSerialized(id).map((r) => r.map((v) => (v === undefined || v === '' ? null : v)));
}

function ok(r: TransferResult) {
  if (!r.ok) throw new Error('error' in r ? r.error.message : 'confirm');
  return r;
}

const opts = (o: Partial<TransferOptions> & Pick<TransferOptions, 'from' | 'to'>): TransferOptions => ({
  label: 'перенос',
  askOverwrite: false,
  ...o,
});

beforeEach(async () => {
  svc = new CoreService(join(dir, 'bak'));
  A = await svc.open(
    await xlsx('А.xlsx', {
      Заказы: [
        ['Товар', 'Цена', 'Кол', 'Сумма'],
        ['чай', 100, 2, { formula: 'B2*C2' }],
        ['кофе', 250, 1, { formula: 'B3*C3' }],
        ['сок', 80, 5, { formula: 'B4*C4+B2' }],
      ],
      Итоги: [[{ formula: 'SUM(Заказы!D2:D4)' }]],
    }),
  );
  B = await svc.open(
    await xlsx('Б.xlsx', {
      Архив: [
        ['Товар', 'Цена', 'Кол', 'Сумма'],
        ['хлеб', 40, 3, 120],
      ],
    }),
  );
});

describe('Критерий 9: перенос строк между двумя открытыми файлами работает в обе стороны', () => {
  it('А → Б: строки уходят из А и встают в Б, формулы внутри строки следуют за ней', async () => {
    const r = ok(
      await svc.transfer(
        opts({ from: { docId: A.docId, sheet: A.sheets[0].id, kind: 'rows', rows: [1, 2] }, to: { docId: B.docId, sheet: B.sheets[0].id, mode: 'insertRows', row: 2 } }),
      ),
    );
    expect(grid(B.docId)).toEqual([
      ['Товар', 'Цена', 'Кол', 'Сумма'],
      ['хлеб', 40, 3, 120],
      ['чай', 100, 2, '=B3*C3'],
      ['кофе', 250, 1, '=B4*C4'],
    ]);
    // В А осталась строка «сок»; её формула ссылалась на удалённую B2 — это видно в отчёте.
    expect(grid(A.docId)[0]).toEqual(['Товар', 'Цена', 'Кол', 'Сумма']);
    expect(grid(A.docId)[1].slice(0, 3)).toEqual(['сок', 80, 5]);
    expect(r.report.steps.join(' ')).toContain('Б.xlsx');
    expect(r.report.notes.join(' ')).toMatch(/ссылавшихся/);
    expect(r.docs.map((d) => d.docId).sort()).toEqual([A.docId, B.docId].sort());
  });

  it('Б → А: обратное направление', async () => {
    ok(
      await svc.transfer(
        opts({ from: { docId: B.docId, sheet: B.sheets[0].id, kind: 'rows', rows: [1] }, to: { docId: A.docId, sheet: A.sheets[0].id, mode: 'insertRows', row: 1 } }),
      ),
    );
    expect(grid(B.docId)).toEqual([['Товар', 'Цена', 'Кол', 'Сумма']]);
    const a = grid(A.docId);
    expect(a[1]).toEqual(['хлеб', 40, 3, 120]);
    // Строки А сдвинулись вниз, их формулы — вместе с ними.
    expect(a[2]).toEqual(['чай', 100, 2, '=B3*C3']);
  });

  it('формула со ссылкой за пределы переносимого блока заменяется значением', async () => {
    const r = ok(
      await svc.transfer(
        opts({ from: { docId: A.docId, sheet: A.sheets[0].id, kind: 'rows', rows: [3] }, to: { docId: B.docId, sheet: B.sheets[0].id, mode: 'insertRows' } }),
      ),
    );
    expect(grid(B.docId)[2]).toEqual(['сок', 80, 5, 500]); // 80*5 + 100
    expect(r.report.notes.join(' ')).toMatch(/значениями: 1/);
  });

  it('одно Ctrl+Z в любом из файлов отменяет обе части, Ctrl+Y — повторяет', async () => {
    const before = [grid(A.docId), grid(B.docId)];
    ok(
      await svc.transfer(
        opts({ from: { docId: A.docId, sheet: A.sheets[0].id, kind: 'rows', rows: [1] }, to: { docId: B.docId, sheet: B.sheets[0].id, mode: 'insertRows' } }),
      ),
    );
    const after = [grid(A.docId), grid(B.docId)];
    const u = await svc.undo(B.docId); // отмена из файла-получателя
    expect(u.linked?.docId).toBe(A.docId);
    expect([grid(A.docId), grid(B.docId)]).toEqual(before);
    await svc.redo(A.docId); // повтор из файла-источника
    expect([grid(A.docId), grid(B.docId)]).toEqual(after);
    await svc.undoTo(A.docId, -1);
    expect([grid(A.docId), grid(B.docId)]).toEqual(before);
  });

  it('закрытие связанной вкладки не разрешает отменить только половину переноса', async () => {
    ok(await svc.transfer(opts({
      from: { docId: A.docId, sheet: A.sheets[0].id, kind: 'rows', rows: [1] },
      to: { docId: B.docId, sheet: B.sheets[0].id, mode: 'insertRows' },
    })));
    const recipient = grid(B.docId);
    await svc.close(A.docId);
    await expect(svc.undo(B.docId)).rejects.toMatchObject({ code: 'linkedClosed' });
    expect(grid(B.docId)).toEqual(recipient);
  });

  it('если в другом файле после переноса были действия — понятная ошибка, ничего не отменено', async () => {
    ok(
      await svc.transfer(
        opts({ from: { docId: A.docId, sheet: A.sheets[0].id, kind: 'rows', rows: [1] }, to: { docId: B.docId, sheet: B.sheets[0].id, mode: 'insertRows' } }),
      ),
    );
    const r = await svc.execute(B.docId, { label: '', calls: [{ op: 'moveColumns', params: { columns: ['Кол'], target: 'start' } }], mergePolicy: 'expand', askOverwrite: false });
    expect(r.ok).toBe(true);
    const snap = [grid(A.docId), grid(B.docId)];
    await expect(svc.undo(A.docId)).rejects.toThrow(/Б\.xlsx/);
    expect([grid(A.docId), grid(B.docId)]).toEqual(snap);
  });
});

describe('Другие виды переноса', () => {
  it('лист целиком в другой файл; формула на другой лист заменяется значением', async () => {
    const r = ok(
      await svc.transfer(opts({ from: { docId: A.docId, sheet: A.sheets[1].id, kind: 'sheet' }, to: { docId: B.docId, mode: 'newSheet' } })),
    );
    expect(r.docs[0].sheets.map((s) => s.name)).toEqual(['Архив', 'Итоги']);
    expect(grid(B.docId, 1)).toEqual([[950]]);
    expect((await svc.doc(A.docId)).sheets.map((s) => s.name)).toEqual(['Заказы']);
    await svc.undo(A.docId);
    expect((await svc.doc(A.docId)).sheets.map((s) => s.name)).toEqual(['Заказы', 'Итоги']);
    expect((await svc.doc(B.docId)).sheets.map((s) => s.name)).toEqual(['Архив']);
  });

  it('единственный лист перенести нельзя, получатель не меняется', async () => {
    const r = await svc.transfer(opts({ from: { docId: B.docId, sheet: B.sheets[0].id, kind: 'sheet' }, to: { docId: A.docId, mode: 'newSheet' } }));
    expect(r.ok).toBe(false);
    expect('error' in r && r.error.message).toMatch(/единственный лист/);
    expect((await svc.doc(A.docId)).sheets).toHaveLength(2);
    expect((await svc.doc(A.docId)).canUndo).toBe(false);
  });

  it('копирование не меняет источник', async () => {
    const before = grid(A.docId);
    ok(
      await svc.transfer(
        opts({ copy: true, from: { docId: A.docId, sheet: A.sheets[0].id, kind: 'cols', cols: [0] }, to: { docId: B.docId, sheet: B.sheets[0].id, mode: 'insertCols', col: 4 } }),
      ),
    );
    expect(grid(A.docId)).toEqual(before);
    expect(grid(B.docId).map((r) => r[4])).toEqual(['Товар', 'чай', 'кофе', 'сок']);
  });

  it('диапазон в ячейки другого файла спрашивает про затирание; со сдвигом — понятная ошибка', async () => {
    const from = { docId: A.docId, sheet: A.sheets[0].id, kind: 'range' as const, rect: { r1: 1, c1: 0, r2: 2, c2: 1 } };
    const r = await svc.transfer(opts({ askOverwrite: true, from, to: { docId: B.docId, sheet: B.sheets[0].id, mode: 'cells', row: 1, col: 0 } }));
    expect(r).toEqual({ ok: false, confirm: { overwritten: 2 } });
    expect(grid(B.docId)[1]).toEqual(['хлеб', 40, 3, 120]);
    const s = await svc.transfer(opts({ from, to: { docId: B.docId, sheet: B.sheets[0].id, mode: 'insertRows' } }));
    expect('error' in s && s.error.message).toMatch(/целых строк/);
  });

  it('внутри одного файла на другой лист: одна запись истории, ссылки наружу сохраняются', async () => {
    const r = ok(
      await svc.transfer(
        opts({ from: { docId: A.docId, sheet: A.sheets[0].id, kind: 'rows', rows: [3] }, to: { docId: A.docId, sheet: A.sheets[1].id, mode: 'insertRows', row: 1 } }),
      ),
    );
    expect(r.docs).toHaveLength(1);
    expect(grid(A.docId, 1)[1]).toEqual(['сок', 80, 5, "=B2*C2+'Заказы'!B2"]);
    expect((await svc.history(A.docId)).items).toHaveLength(1);
  });

  it('«Переместить по условию» → «В новый файл»', async () => {
    const r = ok(
      await svc.conditionToNewFile({
        docId: A.docId,
        sheet: A.sheets[0].id,
        conditions: [{ column: 'Цена', op: 'gt', value: 90 }],
        join: 'and',
        label: 'цена больше 90',
      }),
    );
    const nd = r.docs[0];
    expect(nd.name).toMatch(/Новый файл 1/);
    expect(nd.dirty).toBe(true);
    expect(grid(nd.docId)).toEqual([
      ['Товар', 'Цена', 'Кол', 'Сумма'],
      ['чай', 100, 2, '=B2*C2'],
      ['кофе', 250, 1, '=B3*C3'],
    ]);
    expect(grid(A.docId).map((x) => x[0])).toEqual(['Товар', 'сок']);
    expect(await svc.suggestSavePath(nd.docId)).toMatch(/Новый файл 1\.xlsx$/);
  });
});
