// Быстрое чтение xlsx (сканер XML + облегчённый ExcelJS) должно давать ровно то же, что полный разбор ExcelJS.
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readXlsxFast, readXlsxFull } from '../src/core/io/xlsx';
import { parseSharedStrings, unescapeXml } from '../src/core/io/fast-sheet';
import type { Workbook } from '../src/core/workbook';
import { snapshot } from './helpers';

/**
 * Числа — с точностью до 1e-9: полный путь ExcelJS превращает даты в Date и обратно и теряет
 * последний знак, а быстрый берёт число из файла как есть.
 */
const round = (x: unknown): unknown =>
  typeof x === 'number'
    ? Math.round(x * 1e9) / 1e9
    : Array.isArray(x)
      ? x.map(round)
      : x && typeof x === 'object'
        ? Object.fromEntries(Object.entries(x).map(([k, v]) => [k, round(v)]))
        : x;

function full(wb: Workbook) {
  return round({
    sheets: snapshot(wb),
    extra: wb.order.map((id) => {
      const m = wb.meta.get(id)!;
      return { merges: m.merges, condFormats: m.condFormats, autoFilter: m.autoFilter, frozen: m.frozen };
    }),
    values: wb.order.map((id) => wb.hf.getSheetValues(id)),
    names: wb.hf.listNamedExpressions(),
  });
}

async function richBook(): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Данные');
  ws.columns = [{ width: 18 }, { width: 10 }, { width: 12 }, { width: 14 }];
  ws.addRow(['Товар', 'Цена', 'Кол-во', 'Сумма', 'Дата']);
  ws.addRow(['Яблоки', 120.5, 3, { formula: 'B2*C2', result: 361.5 }, new Date(Date.UTC(2026, 2, 5))]);
  ws.addRow(['Груши & <сливы>', 99, 10, { sharedFormula: 'D2', result: 990 }, new Date(Date.UTC(2025, 11, 31, 12, 30))]);
  ws.addRow(['007', '=не формула', true, { sharedFormula: 'D2', result: 0 }, null]);
  ws.addRow([{ richText: [{ text: 'жирный ', font: { bold: true } }, { text: 'обычный' }] }, { error: '#N/A' }, false]);
  ws.addRow([{ text: 'сайт', hyperlink: 'https://example.com/' }, '  пробелы  ', 'строка\nвторая']);
  ws.getRow(1).font = { bold: true };
  ws.getRow(3).height = 30;
  ws.getCell('B2').numFmt = '#,##0.00 ₽';
  ws.getCell('E2').numFmt = 'dd.mm.yyyy';
  ws.getCell('E3').numFmt = 'dd.mm.yyyy hh:mm';
  ws.getCell('A2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFEE00' } };
  ws.getCell('C2').border = { top: { style: 'thin' }, bottom: { style: 'double', color: { argb: 'FFFF0000' } } };
  ws.getCell('A3').alignment = { horizontal: 'center', wrapText: true };
  ws.getCell('B2').note = 'Цена без НДС';
  ws.getCell('H10').note = 'Примечание на пустой ячейке';
  ws.getCell('C3').dataValidation = { type: 'whole', operator: 'between', formulae: [1, 100], allowBlank: true };
  ws.mergeCells('A8:C8');
  ws.getCell('A8').value = 'Объединено';
  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 1 }];
  ws.autoFilter = 'A1:E6';
  ws.addConditionalFormatting({
    ref: 'B2:B6',
    rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: [100], priority: 1, style: { font: { color: { argb: 'FFFF0000' } } } }],
  });
  const s2 = wb.addWorksheet('2024');
  s2.addRow([{ formula: "'Данные'!D2*2", result: 723 }, { formula: 'SUM(Данные!B2:B3)', result: 219.5 }]);
  s2.addRow([{ formula: 'Итог', result: 0 }]);
  wb.definedNames.add("'Данные'!$B$2:$B$3", 'Цены');
  wb.definedNames.add("'2024'!$A$1", 'Итог');
  const s3 = wb.addWorksheet('Пустой');
  void s3;
  return wb;
}

describe('Быстрое чтение xlsx = полное чтение', () => {
  it.each([
    ['общие строки', { useSharedStrings: true }],
    ['строки в ячейках', { useSharedStrings: false }],
  ])('книга со стилями, датами, примечаниями, ссылками, формулами (%s)', async (_, opts) => {
    const bytes = new Uint8Array(await (await richBook()).xlsx.writeBuffer(opts as ExcelJS.XlsxWriteOptions));
    const fast = await readXlsxFast(await JSZip.loadAsync(bytes));
    expect(fast).not.toBeNull();
    const slow = await readXlsxFull(bytes);
    expect(full(fast!)).toEqual(full(slow));
  });

  it('сущности XML и общие строки с форматированием', () => {
    expect(unescapeXml('a &amp; b &lt;c&gt; &quot;d&quot; &#1046; &#x41;')).toBe('a & b <c> "d" Ж A');
    expect(
      parseSharedStrings(
        '<sst><si><t>раз</t></si><si/><si><r><t>два </t></r><r><rPr/><t xml:space="preserve">три</t></r><rPh><t>фон</t></rPh></si></sst>',
      ),
    ).toEqual(['раз', '', 'два три']);
  });
});
