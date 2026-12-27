// Все типы файлов 1С/BAS в настоящем окне: открыть, увидеть данные, переставить столбцы, отменить, сохранить.
import { existsSync, mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import ExcelJS from 'exceljs';
import { _electron, type ElectronApplication, type Page } from 'playwright';
import { afterAll, beforeAll, expect, it } from 'vitest';
import { FORMATS, shop } from '../tests/format-files';

const dir = mkdtempSync(join(tmpdir(), 'perest-formats-e2e-'));
let app: ElectronApplication;
let page: Page;
const pageErrors: string[] = [];
const read = (r: number, cols: number) => page.evaluate(([a, c]) => (window as any).__perest.read(a, 0, a, c), [r, cols]) as Promise<string[][]>;
const menu = (cmd: string) => app.evaluate(({ BrowserWindow }, c) => BrowserWindow.getAllWindows()[0].webContents.send('menu', c), cmd);
const files = FORMATS.map((f, i) => ({ ...f, path: join(dir, `${i + 1}.${f.ext}`) }));

beforeAll(async () => {
  for (const f of files) writeFileSync(f.path, await f.make(shop('Т1', 20)));
  const { OPENROUTER_API_KEY: _key, ...env } = process.env;
  const exe = process.env.PEREST_E2E_EXE;
  app = await _electron.launch({
    ...(exe ? { executablePath: exe, args: [] } : { args: [resolve('out/main/index.js')] }),
    env: { ...env, PEREST_OPEN: files[0].path, PEREST_USERDATA: join(dir, 'profile') },
  });
  page = await app.firstWindow();
  page.on('pageerror', (e) => pageErrors.push(e.message));
  page.on('console', (m) => m.type() === 'error' && pageErrors.push(m.text()));
});
afterAll(async () => {
  await app?.evaluate(({ app: a }) => a.exit(0)).catch(() => undefined);
  await app?.close().catch(() => undefined);
});

it.each(files)('$title', async ({ path }) => {
  if (path !== files[0].path) await app.evaluate(({ BrowserWindow }, f) => BrowserWindow.getAllWindows()[0].webContents.send('open-path', f), path);
  const title = () => app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].getTitle());
  const name = path.split(/[\\/]/).at(-1)!;
  await expect.poll(title, { timeout: 20_000 }).toContain(name);
  await expect.poll(() => read(0, 5), { timeout: 20_000 }).toEqual([['Артикул', 'Товар', 'Цена', 'Остаток', 'Магазин', 'Дата']]);
  expect((await read(1, 5))[0].map((s) => s.replace(/\s/g, ' '))).toEqual(['00101', 'Сукня «Їжачок»', '1 012,50', '20', 'Т1', '05.03.2026']);

  const command = page.getByTestId('command-input');
  await command.fill('столбец C перед A');
  await command.press('Enter');
  await expect.poll(() => read(0, 2)).toEqual([['Цена', 'Артикул', 'Товар']]);

  // «Сохранить как» предлагает .xlsx, и сохранённый файл читается посторонней библиотекой.
  const out = `${path}.итог.xlsx`;
  const suggested = await app.evaluate(({ dialog }, filePath) => {
    const g = globalThis as Record<string, unknown>;
    const prev = dialog.showSaveDialog;
    dialog.showSaveDialog = (async (...a: unknown[]) => {
      dialog.showSaveDialog = prev;
      g.suggested = (a.at(-1) as { defaultPath?: string }).defaultPath;
      return { canceled: false, filePath };
    }) as never;
    return typeof prev;
  }, out);
  expect(suggested).toBe('function');
  await menu('saveAs');
  await expect.poll(() => existsSync(out), { timeout: 15_000 }).toBe(true);
  expect(await app.evaluate(() => (globalThis as Record<string, unknown>).suggested)).toMatch(/\.xlsx$/);
  const book = new ExcelJS.Workbook();
  await expect.poll(() => book.xlsx.readFile(out).then(() => book.worksheets[0].getCell('B2').value, () => null)).toBe('00101');
  expect(book.worksheets[0].getCell('A2').value).toBe(1012.5);

  await menu('undo');
  await expect.poll(() => read(0, 2)).toEqual([['Артикул', 'Товар', 'Цена']]);
});

it('в окне не было ошибок JavaScript', () => expect(pageErrors).toEqual([]));
