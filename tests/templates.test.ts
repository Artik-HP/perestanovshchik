// Заготовки: каждая с полями по умолчанию действительно выполняется, а все вместе они покрывают весь каталог операций.
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { OPERATIONS } from '../src/core/ops/registry';
import { fillTemplate, quoted, templateDefaults, templates, type TemplateEnv } from '../src/core/templates';
import { CoreService } from '../src/service/service';

const HEAD = ['Артикул', 'Товар', 'Клиент', 'Цена', 'Остаток', 'Статус', 'Дата', 'Комментарий', 'Т1', 'Т9', 'Адрес'];
const STATUS = ['новый', 'в работе', 'готов'];
let dir = '';
const files: Record<string, string> = {};

async function table(name: string, sheets: Record<string, unknown[][]>) {
  const wb = new ExcelJS.Workbook();
  for (const [n, rows] of Object.entries(sheets)) wb.addWorksheet(n).addRows(rows as ExcelJS.CellValue[][]);
  files[name] = join(dir, `${name}.xlsx`);
  await wb.xlsx.writeFile(files[name]);
}

const row = (i: number, empty = false): unknown[] =>
  [`A${i}`, i === 5 ? 'Молоко' : i === 9 ? 'Чай' : `т${i}`, i % 3 === 2 ? null : `к${i % 2}`, empty ? null : i * 10, i % 3 ? i : 0, STATUS[i % 3], new Date(Date.UTC(2026, 0, 20 - i)), i % 2 ? 'срочно' : null, 20, i % 4, 'Киев, ул. Мира; дом 1-А: 2/3'];

beforeAll(async () => {
  dir = await mkdtemp(join(tmpdir(), 'perest-tpl-'));
  const rows = Array.from({ length: 12 }, (_, i) => row(i + 1, i % 4 === 1));
  const full = Array.from({ length: 14 }, (_, i) => row(14 - i));
  await table('Склад', { Склад: [HEAD, ...rows, [], row(13)], Архив: [HEAD, ...full.slice(5)] });
  await table('Поставка', { Склад: [HEAD, ...full] });
});
afterAll(() => rm(dir, { recursive: true, force: true }));

/** Новый сервис с двумя файлами — таблица у каждой заготовки исходная. */
async function open() {
  const s = new CoreService(join(dir, 'backup', 'b'), join(dir, `recipes-${Math.random()}.json`), false, join(dir, `phrases-${Math.random()}.json`));
  const doc = await s.open(files.Склад);
  await s.open(files.Поставка);
  return { s, doc };
}

const ENV: TemplateEnv = {
  columns: HEAD, sheet: 'Склад', sheets: ['Склад', 'Архив'], files: ['Поставка.xlsx'], rows: '3-4', range: 'B2:C4', selectedColumns: ['Цена', 'Остаток'],
};
const selection = { r1: 1, c1: 1, r2: 3, c2: 2 };
const covered = new Set<string>();

describe('Заготовки команд', () => {
  const all = templates();

  it('у каждой есть название, а у мест — разные имена', () => {
    expect(all.length).toBeGreaterThan(45);
    expect(new Set(all.map((x) => x.id)).size).toBe(all.length);
    for (const x of all) {
      expect(x.command, x.title).toBeTruthy();
      expect(x.command.replace(/\{[^{}:]+:[a-z]+(?::[^{}]*)?\}/g, ''), x.title).not.toMatch(/[{}]/);
      expect(new Set(x.slots.map((s) => s.name)).size, x.title).toBe(x.slots.length);
    }
  });

  it.each(all.map((x) => [x.title, x] as const))('«%s» выполняется', async (_, tpl) => {
    const values = templateDefaults(tpl, ENV);
    // Каждый вариант выбора — отдельная проверка.
    const variants = [values, ...tpl.slots.flatMap((s) => (s.type === 'choice' ? s.options.slice(1).map((o) => ({ ...values, [s.name]: [o] })) : []))];
    for (const v of variants) {
      const { s, doc } = await open();
      const text = fillTemplate(tpl, v)!;
      const r = await s.command(doc.docId, { sheet: doc.sheets[0].id, text, selection });
      expect(r.ok ? 'ok' : JSON.stringify(r), text).toBe('ok');
      if (!r.ok) continue;
      for (const c of r.report.recipe) covered.add(c.op);
      // Одно Ctrl+Z возвращает файл.
      const target = [r.doc, ...(r.docs ?? [])].find((d) => d.docId === doc.docId)!;
      expect(target.canUndo, text).toBe(true);
      expect((await s.undo(doc.docId)).dirty, text).toBe(false);
    }
  });

  it('заготовки покрывают все операции каталога', () => {
    expect(OPERATIONS.map((o) => o.name).filter((n) => !covered.has(n))).toEqual([]);
  });

  it('незаполненное поле — команды нет; кавычки и столбец без названия', () => {
    const tpl = all.find((x) => x.id === 'columns-1')!;
    const [a, b] = tpl.slots.map((s) => s.name);
    expect(fillTemplate(tpl, { [a]: ['Цена'], [b]: [''] })).toBeNull();
    expect(fillTemplate(tpl, { [a]: ['#C'], [b]: ['Цена, руб и коп'] })).toBe('столбец C после «Цена, руб и коп»');
    expect(quoted('ООО «Ромашка»')).toBe('"ООО «Ромашка»"');
  });
});
