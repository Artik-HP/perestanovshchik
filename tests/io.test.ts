import iconv from 'iconv-lite';
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { History } from '../src/core/history';
import { readCsv } from '../src/core/io/csv';
import { detectLosses, readXlsx, writeXlsx } from '../src/core/io/xlsx';
import { book, formula, value } from './helpers';

describe('Критерий 6: CSV в Windows-1251 с «;»', () => {
  it('кириллица без искажений, числа и даты распознаны', () => {
    const text = 'Товар;Цена;Дата\r\nЧайник «Ёж»;1 234,50;05.03.2026\r\n"Стол; дубовый";10;01.01.2025\r\n';
    const { wb, encoding, delimiter } = readCsv(new Uint8Array(iconv.encode(text, 'win1251')));
    expect(encoding).toBe('windows-1251');
    expect(delimiter).toBe(';');
    expect(value(wb, 'Лист1', 'A2')).toBe('Чайник «Ёж»');
    expect(value(wb, 'Лист1', 'A3')).toBe('Стол; дубовый');
    expect(value(wb, 'Лист1', 'B2')).toBe(1234.5);
    expect(value(wb, 'Лист1', 'C2')).toBe(46086); // 05.03.2026
  });

  it('UTF-8 с BOM и запятая', () => {
    const bytes = new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode('Имя,Возраст\nАня,30\n')]);
    const { wb, encoding, delimiter } = readCsv(bytes);
    expect([encoding, delimiter]).toEqual(['utf-8-bom', ',']);
    expect(value(wb, 'Лист1', 'B2')).toBe(30);
  });
});

describe('XLSX: чтение и запись через адаптер', () => {
  it('формулы, стили, объединения и ширины переживают сохранение после перемещения', async () => {
    const { wb, h } = book(
      { Лист1: [['Товар', 'Цена', 'Кол', 'Сумма'], ['a', 10, 2, '=B2*C2'], ['b', 5, 3, '=B3*C3']] },
      { Лист1: { merges: [{ r1: 4, c1: 4, r2: 4, c2: 5 }], colWidths: new Map([[1, 25]]) } },
    );
    h.execute('', [{ op: 'moveColumns', params: { columns: ['Цена'], target: { after: 'Кол' } } }]);
    const bytes = await writeXlsx(wb);
    const back = await readXlsx(bytes);
    expect(formula(back.wb, 'Лист1', 'D2')).toBe('=C2*B2');
    expect(value(back.wb, 'Лист1', 'D2')).toBe(20);
    const m = back.wb.meta.get(back.wb.order[0])!;
    expect(m.colWidths.get(2)).toBe(25);
    expect(m.merges).toEqual([{ r1: 4, c1: 4, r2: 4, c2: 5 }]);
    expect(back.losses).toEqual([]);
  });

  it('выпадающий список и условное форматирование читаются и сохраняются', async () => {
    const src = new ExcelJS.Workbook();
    const ws = src.addWorksheet('Лист1');
    ws.getCell('A1').value = 'Статус';
    ws.getCell('A2').value = 'Да';
    ws.getCell('B1').value = 'Сумма';
    ws.getCell('A2').dataValidation = { type: 'list', allowBlank: true, formulae: ['"Да,Нет"'] };
    ws.addConditionalFormatting({
      ref: 'B2:B5',
      rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: ['10'], priority: 1, style: { font: { bold: true } } }],
    });
    const { wb } = await readXlsx(new Uint8Array((await src.xlsx.writeBuffer()) as ArrayBuffer));
    new History(wb).execute('', [{ op: 'moveColumns', params: { columns: ['A'], target: 'end' } }]);
    const back = await readXlsx(await writeXlsx(wb));
    const m = back.wb.meta.get(back.wb.order[0])!;
    expect(m.cells.get('1:1')?.validation).toMatchObject({ type: 'list', formulae: ['"Да,Нет"'] });
    expect(m.condFormats[0].rect).toEqual({ r1: 1, c1: 0, r2: 4, c2: 0 });
  });

  it('текст «007» и «05.03.2026» остаётся текстом после загрузки и сохранения', async () => {
    const src = new ExcelJS.Workbook();
    const ws = src.addWorksheet('Л');
    ws.getCell('A1').value = '007';
    ws.getCell('B1').value = '05.03.2026';
    const { wb } = await readXlsx(new Uint8Array((await src.xlsx.writeBuffer()) as ArrayBuffer));
    expect(value(wb, 'Л', 'A1')).toBe('007');
    const back = new ExcelJS.Workbook();
    await back.xlsx.load((await writeXlsx(wb)) as unknown as ArrayBuffer);
    expect(back.getWorksheet('Л')!.getCell('B1').value).toBe('05.03.2026');
  });

  it('предупреждение о диаграммах и макросах по составу архива', async () => {
    const JSZip = (await import('jszip')).default;
    const zip = new JSZip();
    zip.file('xl/charts/chart1.xml', '<c/>');
    zip.file('xl/charts/chart2.xml', '<c/>');
    zip.file('xl/pivotTables/pivotTable1.xml', '<p/>');
    zip.file('xl/vbaProject.bin', 'x');
    const losses = await detectLosses(await zip.generateAsync({ type: 'uint8array' }));
    expect(losses).toEqual(['диаграммы: 2', 'сводные таблицы: 1', 'макросы VBA']);
  });
});
