import { mkdtempSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { beforeAll, describe, expect, it } from 'vitest';
import { formatNumber, formatValue, formulaToRu } from '../src/core/format';
import { CoreService } from '../src/service/service';

describe('Русские форматы', () => {
  it('числа, проценты, валюта, даты', () => {
    expect(formatNumber(1234.5)).toBe('1234,5');
    expect(formatNumber(1234567.891, '#,##0.00')).toBe('1 234 567,89');
    expect(formatNumber(0.256, '0.0%')).toBe('25,6%');
    expect(formatNumber(1500, '#,##0 ₽')).toBe('1 500 ₽');
    expect(formatValue(46086, 'dd.mm.yyyy')).toBe('05.03.2026');
    expect(formatValue(46086, 'yyyy-mm-dd')).toBe('05.03.2026');
    expect(formatValue(true)).toBe('ИСТИНА');
  });

  it('формула по-русски: имена функций, «;», десятичная запятая; строки не трогаются', () => {
    expect(formulaToRu('=SUM(A1:A3, 1.5)')).toBe('=СУММ(A1:A3; 1,5)');
    expect(formulaToRu('=IF(B2>0,"a,b","SUM(")')).toBe('=ЕСЛИ(B2>0;"a,b";"SUM(")');
    expect(formulaToRu("='Лист 1'!A1+Sheet2!B1")).toBe("='Лист 1'!A1+Sheet2!B1");
  });
});

describe('CoreService', () => {
  let dir: string;
  let file: string;
  beforeAll(async () => {
    dir = mkdtempSync(join(tmpdir(), 'perest-'));
    file = join(dir, 'Тест.xlsx');
    const b = new ExcelJS.Workbook();
    const ws = b.addWorksheet('Лист1');
    ws.addRows([
      ['Товар', 'Цена', 'Кол'],
      ['чай', 100, 2],
      ['кофе', 250.5, 1],
    ]);
    ws.getCell('B2').numFmt = '#,##0.00';
    ws.getCell('A1').font = { bold: true };
    writeFileSync(file, new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer));
  });

  it('открывает, отдаёт видимую часть, статистику и формулу', async () => {
    const s = new CoreService(join(dir, 'Резервные копии'));
    const d = await s.open(file);
    expect(d.sheets[0]).toMatchObject({ name: 'Лист1', rows: 3, cols: 3 });
    const vp = await s.viewport(d.docId, d.sheets[0].id, { r1: 0, c1: 0, r2: 10, c2: 10 });
    const b2 = vp.cells.find(([r, c]) => r === 1 && c === 1)!;
    expect(b2[2]).toBe('100,00');
    const a1 = vp.cells.find(([r, c]) => r === 0 && c === 0)!;
    expect(vp.styles[a1[3]]).toMatchObject({ b: true });
    const st = await s.stats(d.docId, d.sheets[0].id, [{ r1: 1, c1: 1, r2: 2, c2: 2 }]);
    expect(st).toMatchObject({ sum: '353,5', avg: '88,375', count: 4 });
  });

  it('ручное действие с затиранием: просит подтверждение и ничего не меняет', async () => {
    const s = new CoreService(join(dir, 'Резервные копии'));
    const d = await s.open(file);
    const call = { op: 'moveRange', params: { from: 'A2', to: 'A3' } };
    const r1 = await s.execute(d.docId, { label: '', calls: [call], mergePolicy: 'ask', askOverwrite: true });
    expect(r1).toEqual({ ok: false, confirm: { overwritten: 1 } });
    expect((await s.doc(d.docId)).canUndo).toBe(false);
    expect((await s.doc(d.docId)).canRedo).toBe(false);
    const r2 = await s.execute(d.docId, { label: '', calls: [call], mergePolicy: 'ask', askOverwrite: false });
    expect(r2.ok).toBe(true);
  });

  it('ошибка операции приходит понятным текстом с вариантами', async () => {
    const s = new CoreService(join(dir, 'Резервные копии'));
    const d = await s.open(file);
    const r = await s.execute(d.docId, {
      label: '',
      calls: [{ op: 'moveColumns', params: { columns: ['Цна'], target: 'end' } }],
      mergePolicy: 'ask',
      askOverwrite: true,
    });
    expect(r).toMatchObject({ ok: false, error: { code: 'columnNotFoundSimilar' } });
  });

  it('сохранение: имя «(изменено)», резервная копия перед перезаписью', async () => {
    const s = new CoreService(join(dir, 'Резервные копии'));
    const d = await s.open(file);
    const suggested = await s.suggestSavePath(d.docId);
    expect(suggested).toBe(join(dir, 'Тест (изменено).xlsx'));
    await s.save(d.docId, suggested);
    expect(readdirSync(dir)).toContain('Тест (изменено).xlsx');
    await s.save(d.docId, file);
    expect(readdirSync(join(dir, 'Резервные копии'))[0]).toMatch(/^Тест .*\.xlsx$/);
  });
});

describe('Книга: листы с именами-числами', () => {
  it('порядок листов сохраняется, ссылки между листами считаются', async () => {
    const { Workbook } = await import('../src/core/workbook');
    const wb = Workbook.create([
      { name: 'Итоги', cells: [['=\'2024\'!A1*2']] },
      { name: '2024', cells: [[21]] },
    ]);
    expect(wb.sheetNames()).toEqual(['Итоги', '2024']);
    expect(wb.value(wb.sheetId('Итоги'), 0, 0)).toBe(42);
  });
});
