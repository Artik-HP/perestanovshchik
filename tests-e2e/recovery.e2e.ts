import { existsSync, mkdtempSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import ExcelJS from 'exceljs';
import { _electron, type ElectronApplication } from 'playwright';
import { expect, it } from 'vitest';

it('автокопия переживает аварийное завершение, открывается из окна восстановления и удаляется после отказа от правок', async () => {
  const root = mkdtempSync(join(tmpdir(), 'perest-crash-e2e-'));
  const source = join(root, 'Остатки.xlsx');
  const profile = join(root, 'profile');
  const copies = join(profile, 'recovery');
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('Склад').addRows([['Товар', 'Остаток'], ['Чай', 7]]);
  await workbook.xlsx.writeFile(source);

  async function launch(path?: string) {
    const { OPENROUTER_API_KEY: _key, PEREST_OPEN: _path, ...env } = process.env;
    const exe = process.env.PEREST_E2E_EXE;
    return _electron.launch({
      ...(exe ? { executablePath: exe, args: [] } : { args: [resolve('out/main/index.js')] }),
      env: { ...env, PEREST_USERDATA: profile, PEREST_RECOVERY_INTERVAL_MS: '300', ...(path ? { PEREST_OPEN: path } : {}) },
    });
  }
  async function exit(app: ElectronApplication | undefined) {
    if (!app) return;
    await app.evaluate(({ app }) => app.exit(0)).catch(() => undefined);
    await app.close().catch(() => undefined);
  }
  let app: ElectronApplication | undefined;
  try {
    app = await launch(source);
    let page = await app.firstWindow();
    const head = () => page.evaluate(() => (window as any).__perest.read(0, 0, 0, 1));
    await expect.poll(head, { timeout: 12_000 }).toEqual([['Товар', 'Остаток']]);
    const command = page.getByTestId('command-input');
    await command.fill('столбец B перед A');
    await command.press('Enter');
    const hasSnapshot = () => existsSync(copies) && readdirSync(copies).some((name) => name.endsWith('.book'));
    await expect.poll(hasSnapshot, { timeout: 12_000 }).toBe(true);
    await exit(app); // Принудительный выход без обработки закрытия окном.

    app = await launch();
    page = await app.firstWindow();
    const banner = page.getByTestId('recovery-banner');
    await banner.getByRole('button', { name: 'Восстановление файлов' }).click();
    const restore = page.getByTestId('recovery');
    await restore.getByText('Остатки.xlsx', { exact: true }).waitFor();
    await restore.getByRole('button', { name: 'Восстановить выбранные' }).click();
    await expect.poll(head, { timeout: 12_000 }).toEqual([['Остаток', 'Товар']]);
    const original = await new ExcelJS.Workbook().xlsx.readFile(source);
    expect(original.worksheets[0].getCell('A1').value).toBe('Товар');

    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'closeDoc'));
    await page.getByRole('button', { name: 'Не сохранять', exact: true }).click();
    await expect.poll(hasSnapshot, { timeout: 12_000 }).toBe(false);
  } finally {
    await exit(app);
  }
});
