// Создаёт учебный файл resources/demo/Демо.xlsx — на нём построены все примеры ИНСТРУКЦИЯ.md.
// В файле есть всё, о чём просит ТЗ: формулы (и между листами), объединённые ячейки,
// выпадающий список и условное форматирование. Запуск: npm run demo
import { mkdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import ExcelJS from 'exceljs';

const root = resolve(import.meta.dirname, '..');
const outDir = join(root, 'resources', 'demo');
mkdirSync(outDir, { recursive: true });
const out = join(outDir, 'Демо.xlsx');

const wb = new ExcelJS.Workbook();
wb.creator = 'Перестановщик таблиц';
const date = (d) => new Date(Date.UTC(2026, 10, d)); // ноябрь 2026
const header = (ws) => {
  const row = ws.getRow(1);
  row.font = { bold: true };
  row.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDE7F7' } };
  ws.views = [{ state: 'frozen', ySplit: 1 }];
};

// ── Заказы: формулы в строках, выпадающий список, условное форматирование ──
const orders = wb.addWorksheet('Заказы');
orders.columns = [
  { header: 'Дата', key: 'date', width: 12, style: { numFmt: 'dd.mm.yyyy' } },
  { header: 'Клиент', key: 'client', width: 16 },
  { header: 'Товар', key: 'item', width: 16 },
  { header: 'Цена', key: 'price', width: 10, style: { numFmt: '#,##0' } },
  { header: 'Количество', key: 'qty', width: 12 },
  { header: 'Сумма', key: 'sum', width: 12, style: { numFmt: '#,##0' } },
  { header: 'Статус', key: 'status', width: 12 },
  { header: 'Комментарий', key: 'note', width: 22 },
];
const rows = [
  [3, 'Альфа', 'Чай зелёный', 450, 10, 'оплачен', ''],
  [5, 'Бета', 'Кофе', 1200, 4, 'новый', 'срочно'],
  [2, 'Гамма', 'Сахар', 90, 30, 'отгружен', ''],
  [9, 'Альфа', 'Кофе', 1200, 12, 'в работе', ''],
  [4, 'Дельта', 'Чай чёрный', 380, 25, 'оплачен', 'позвонить'],
  [11, 'Бета', 'Печенье', 150, 40, 'новый', ''],
  [7, 'Гамма', 'Чай зелёный', 450, 6, 'оплачен', ''],
  [12, 'Омега', 'Кофе', 1200, 2, 'новый', 'срочно'],
  [1, 'Дельта', 'Сахар', 90, 50, 'отгружен', ''],
  [10, 'Альфа', 'Печенье', 150, 15, 'в работе', ''],
  [6, 'Омега', 'Чай чёрный', 380, 8, 'оплачен', ''],
  [8, 'Бета', 'Мёд', 700, 9, 'новый', ''],
];
rows.forEach(([d, client, item, price, qty, status, note], i) => {
  const r = i + 2;
  orders.addRow({ date: date(d), client, item, price, qty, sum: { formula: `D${r}*E${r}` }, status, note });
});
header(orders);
const last = rows.length + 1;
for (let r = 2; r <= last; r++) {
  orders.getCell(`G${r}`).dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ['"новый,в работе,оплачен,отгружен"'],
    showErrorMessage: true,
    errorTitle: 'Статус',
    error: 'Выберите статус из списка',
  };
}
orders.addConditionalFormatting({
  ref: `F2:F${last}`,
  rules: [
    {
      type: 'cellIs',
      operator: 'greaterThan',
      priority: 1,
      formulae: ['9999'],
      style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } }, font: { color: { argb: 'FF006100' } } },
    },
  ],
});

// ── Итоги: объединённая ячейка-заголовок и формулы со ссылками на другой лист ──
const totals = wb.addWorksheet('Итоги');
totals.getColumn(1).width = 26;
totals.getColumn(2).width = 14;
totals.getColumn(3).width = 14;
totals.mergeCells('A1:C1');
totals.getCell('A1').value = 'Итоги по заказам за ноябрь';
totals.getCell('A1').font = { bold: true, size: 14 };
totals.getCell('A1').alignment = { horizontal: 'center' };
const range = (col) => `Заказы!${col}2:${col}${last}`;
const lines = [
  ['Показатель', 'Значение', null],
  ['Всего заказов', { formula: `COUNTA(${range('A')})` }, '#,##0'],
  ['Сумма всех заказов', { formula: `SUM(${range('F')})` }, '#,##0'],
  ['Оплачено', { formula: `SUMIF(${range('G')},"оплачен",${range('F')})` }, '#,##0'],
  ['Средний заказ', { formula: 'B4/B3' }, '#,##0'],
  ['Самый крупный заказ', { formula: `MAX(${range('F')})` }, '#,##0'],
];
lines.forEach(([label, value, fmt], i) => {
  const r = totals.getRow(i + 2);
  r.getCell(1).value = label;
  r.getCell(2).value = value;
  if (fmt) r.getCell(2).numFmt = fmt;
  if (i === 0) r.font = { bold: true };
});

// ── Склад: два похожих столбца «Цена …» — на них показан уточняющий вопрос ──
const stock = wb.addWorksheet('Склад');
stock.columns = [
  { header: 'Товар', key: 'item', width: 16 },
  { header: 'Остаток', key: 'left', width: 10 },
  { header: 'Цена закупки', key: 'buy', width: 14, style: { numFmt: '#,##0' } },
  { header: 'Цена продажи', key: 'sell', width: 14, style: { numFmt: '#,##0' } },
  { header: 'Поставщик', key: 'vendor', width: 16 },
];
[
  ['Чай зелёный', 120, 300, 450, 'Восток'],
  ['Чай чёрный', 0, 250, 380, 'Восток'],
  ['Кофе', 35, 800, 1200, 'Зерно'],
  ['Сахар', 0, 60, 90, 'Сладко'],
  ['Печенье', 64, 90, 150, 'Сладко'],
  ['Мёд', 12, 450, 700, 'Пасека'],
].forEach(([item, left, buy, sell, vendor]) => stock.addRow({ item, left, buy, sell, vendor }));
header(stock);

await wb.xlsx.writeFile(out);
console.log(`Учебный файл: ${out}`);
