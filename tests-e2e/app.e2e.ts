// Сквозная проверка интерфейса: настоящее окно, клавиатура и мышь.
import { mkdtempSync, mkdirSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import ExcelJS from 'exceljs';
import { _electron as electron, type ElectronApplication, type Page } from 'playwright';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { MockOpenRouter, toolReply } from '../tests/mock-openrouter';

let app: ElectronApplication;
/** Подменный OpenRouter: реальная сеть в автотестах не используется. */
const mock = new MockOpenRouter();
let appOutput = '';
let page: Page;
const dir = mkdtempSync(join(tmpdir(), 'perest-e2e-'));
const file = join(dir, 'Продажи.xlsx');
/** Тестовый ключ: проверяется, что он нигде не лежит открытым текстом. */
const AI_KEY = 'sk-or-v1-e2e-SECRET-5f3a9c71d2';

interface Hook {
  sel: { kind: string; ranges: { r1: number; c1: number; r2: number; c2: number }[] };
  hist: { items: unknown[]; undone: number } | null;
  pointOf(row: number, col: number): { x: number; y: number };
  read(r1: number, c1: number, r2: number, c2: number): Promise<string[][]>;
}

const hook = <T>(fn: (h: Hook) => T | Promise<T>) =>
  page.evaluate(`(${fn.toString()})(window.__perest)`) as Promise<Awaited<T>>;
const read = (r1: number, c1: number, r2: number, c2: number) =>
  page.evaluate(([a, b, c, d]) => (window as any).__perest.read(a, b, c, d), [r1, c1, r2, c2]) as Promise<string[][]>;
const point = (row: number, col: number) =>
  page.evaluate(([r, c]) => (window as any).__perest.pointOf(r, c), [row, col]) as Promise<{ x: number; y: number }>;
const headers = async () => (await read(0, 0, 0, 3))[0] ?? [];

/** Ждёт, пока условие станет истинным (интерфейс асинхронный). При неудаче — скриншот. */
let failNo = 0;
const pageErrors: string[] = [];
async function until(check: () => Promise<boolean>, ms = 10_000, show?: () => Promise<unknown>) {
  const end = Date.now() + ms;
  while (Date.now() < end) {
    if (await check().catch(() => false)) return;
    await page.waitForTimeout(50);
  }
  const shot = resolve(`tests-e2e/screens/fail-${++failNo}.png`);
  mkdirSync(resolve('tests-e2e/screens'), { recursive: true });
  await page.screenshot({ path: shot }).catch(() => undefined);
  const last = show ? JSON.stringify(await show().catch((e) => String(e))) : '';
  throw new Error(`timeout ${last} (${shot})`);
}

/** Ждёт нужного порядка заголовков. */
const headersBe = (s: string) => until(async () => (await headers()).join() === s, 10_000, headers);

beforeAll(async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Лист1');
  ws.addRow(['Товар', 'Цена', 'Кол-во', 'Сумма']);
  ws.addRow(['Яблоки', 120.5, 3, { formula: 'B2*C2' }]);
  ws.addRow(['Груши', 99, 10, { formula: 'B3*C3' }]);
  ws.addRow(['Сливы', 1500, 2, { formula: 'B4*C4' }]);
  await wb.xlsx.writeFile(file);

  const userData = join(dir, 'userData');
  mkdirSync(userData);
  const openrouter = await mock.start();
  // Ключ из окружения разработчика в тест не попадает: ключ задаётся через «Настройки → ИИ».
  const { OPENROUTER_API_KEY: _ignored, ...env } = process.env;
  // PEREST_E2E_EXE — те же тесты на собранной программе (npm run test:dist), иначе — на out/main.
  const exe = process.env.PEREST_E2E_EXE;
  app = await electron.launch({
    ...(exe ? { executablePath: exe, args: [] } : { args: [resolve('out/main/index.js')] }),
    env: { ...env, PEREST_OPEN: file, PEREST_USERDATA: userData, PEREST_OPENROUTER_URL: openrouter },
  });
  app.process().stdout?.on('data', (d) => (appOutput += String(d)));
  app.process().stderr?.on('data', (d) => (appOutput += String(d)));
  page = await app.firstWindow();
  // Физическая мышь рабочего стола может перебить ввод Playwright во время наведения или перетаскивания.
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setIgnoreMouseEvents(true));
  // Ошибки страницы копятся и проверяются в конце: интерфейс не должен падать.
  page.on('pageerror', (e) => pageErrors.push(e.message));
  page.on('console', (m) => m.type() === 'error' && pageErrors.push(m.text()));
  await until(async () => (await headers())[0] === 'Товар', 30_000, async () => ({
    status: await page.getByTestId('status-msg').innerText(),
    appOutput: appOutput.slice(-2500),
    pageErrors,
  }));
});

afterAll(async () => {
  // После тестов в файлах есть несохранённые изменения — окно спросило бы «Сохранить?».
  // Завершаем процесс без вопроса (сам вопрос — отдельное поведение программы).
  await app?.evaluate(({ app: a }) => a.exit(0)).catch(() => undefined);
  await app?.close().catch(() => undefined);
  await mock.stop();
});

describe('Интерфейс', () => {
  it('файл открыт, заголовок окна с именем файла, видны значения формул по-русски', async () => {
    expect(await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].getTitle())).toContain('Продажи.xlsx');
    expect(await read(0, 0, 3, 3)).toEqual([
      ['Товар', 'Цена', 'Кол-во', 'Сумма'],
      ['Яблоки', '120,5', '3', '361,5'],
      ['Груши', '99', '10', '990'],
      ['Сливы', '1500', '2', '3000'],
    ]);
  });

  it('в окне нет английских надписей (критерий 11)', async () => {
    const text = await page.evaluate(() => {
      const parts = [document.body.innerText];
      for (const el of document.querySelectorAll('[title],[aria-label],[placeholder]'))
        for (const a of ['title', 'aria-label', 'placeholder']) parts.push(el.getAttribute(a) ?? '');
      return parts.join('\n');
    });
    const words = (text.split(dir).join('').replace(/Продажи\.xlsx/g, '').match(/[A-Za-z]{3,}/g) ?? []).filter(
      (w) => !['Ctrl', 'Shift', 'Alt', 'Esc', 'Del', 'Enter', 'Tab', 'Home', 'End', 'PageUp', 'PageDown', 'Excel', 'CSV'].includes(w),
    );
    expect(words).toEqual([]);
  });

  it('клик по заголовку столбца, Alt+Shift+→ двигает столбец, Ctrl+Z возвращает', async () => {
    const p = await point(-1, 1);
    await page.mouse.click(p.x, p.y);
    await until(async () => (await hook((h) => h.sel.kind)) === 'cols');
    await page.keyboard.press('Alt+Shift+ArrowRight');
    await headersBe('Товар,Кол-во,Цена,Сумма');
    // Формула «Сумма» по-прежнему считает правильно — ссылки пошли за столбцами.
    expect((await read(1, 3, 1, 3))[0][0]).toBe('361,5');
    // Выделение переехало вместе со столбцом.
    expect(await hook((h) => h.sel.ranges[0].c1)).toBe(2);
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
    await page.keyboard.press('Control+y');
    await headersBe('Товар,Кол-во,Цена,Сумма');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
  });

  it('перетаскивание выделенного заголовка столбца мышью', async () => {
    const a = await point(-1, 0);
    await page.mouse.click(a.x, a.y);
    await until(async () => (await hook((h) => h.sel.kind)) === 'cols');
    // Левее середины столбца D — вставка перед ним.
    const b = { ...(await point(-1, 3)), x: (await point(-1, 3)).x - 15 };
    await page.mouse.move(a.x, a.y);
    await page.mouse.down();
    for (let i = 1; i <= 10; i++) await page.mouse.move(a.x + ((b.x - a.x) * i) / 10, a.y);
    // Во время перетаскивания внизу видна подсказка.
    expect(await page.getByTestId('status-msg').innerText()).toMatch(/Отпустите/);
    await page.mouse.up();
    await headersBe('Цена,Кол-во,Товар,Сумма');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
  });

  it('строки клавиатурой при русской раскладке: Alt+Shift+↓, затем «История»', async () => {
    const p = await point(1, -1);
    await page.mouse.click(p.x, p.y);
    await until(async () => (await hook((h) => h.sel.kind)) === 'rows');
    await page.keyboard.press('Alt+Shift+ArrowDown');
    await until(async () => (await read(1, 0, 2, 0)).flat().join() === 'Груши,Яблоки');
    expect(await hook((h) => h.hist!.items.length)).toBeGreaterThan(0);
    await page.keyboard.press('Control+z');
    await until(async () => (await read(1, 0, 2, 0)).flat().join() === 'Яблоки,Груши');
  });

  it('контекстное меню на русском', async () => {
    const p = await point(2, 1);
    await page.mouse.click(p.x, p.y, { button: 'right' });
    const menu = page.getByTestId('context-menu');
    await menu.waitFor();
    expect(await menu.innerText()).toMatch(/Вырезать/);
    await page.keyboard.press('Escape');
    await menu.waitFor({ state: 'detached' });
  });

  it('строка формул и строка состояния следуют за выделением', async () => {
    const bar = () =>
      page.evaluate(() =>
        ['address', 'formula', 'status-sel'].map((id) => (document.querySelector(`[data-testid=${id}]`) as HTMLElement).innerText),
      );
    const d = await point(1, 3);
    await page.mouse.click(d.x, d.y);
    await until(async () => (await bar()).join('|') === 'D2|=B2*C2|', 5_000, bar);
    const r = await point(2, -1);
    await page.mouse.click(r.x, r.y);
    await until(async () => (await bar())[2].startsWith('Выделено: 4 ячейки'), 5_000, bar);
  });

  it('«Два файла рядом»: строки переносятся в обе стороны, одно Ctrl+Z отменяет обе части (критерий 9)', async () => {
    const file2 = join(dir, 'Архив.xlsx');
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Архив').addRows([
      ['Товар', 'Цена', 'Кол-во', 'Сумма'],
      ['Хлеб', 40, 3, 120],
    ]);
    await wb.xlsx.writeFile(file2);
    await app.evaluate(({ BrowserWindow }, f) => BrowserWindow.getAllWindows()[0].webContents.send('open-path', f), file2);
    await until(async () => (await hook((h: any) => h.docs.length)) === 2);
    await page.click('[data-cmd="splitView"]');
    await until(async () => (await hook((h: any) => h.panes.length)) === 2);
    const pp = (i: number, r: number, c: number) =>
      page.evaluate(([a, b, d]) => (window as any).__perest.pointOfPane(a, b, d), [i, r, c]) as Promise<{ x: number; y: number }>;
    const docOf = (i: number) =>
      page.evaluate((k) => {
        const h = (window as any).__perest;
        return h.docs.find((d: any) => d.docId === h.panes[k].docId).name as string;
      }, i);
    // Слева — «Архив» (открыт последним), справа — «Продажи».
    const archive = (await docOf(0)) === 'Архив.xlsx' ? 0 : 1;
    const sales = 1 - archive;
    await until(async () => !!(await pp(sales, 1, -1)));

    // Продажи → Архив: строка «Яблоки» — Ctrl+X, затем Ctrl+Shift+V под «Хлебом».
    let p = await pp(sales, 1, -1);
    await page.mouse.click(p.x, p.y);
    await until(async () => (await hook((h) => h.sel.kind)) === 'rows');
    await page.keyboard.press('Control+x');
    p = await pp(archive, 2, 0);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.press('Control+Shift+v');
    const archiveRows = ['Товар,Цена,Кол-во,Сумма', 'Хлеб,40,3,120', 'Яблоки,120,5,3,361,5'];
    await until(async () => (await read(0, 0, 2, 3)).map((r) => r.join()).join('|') === archiveRows.join('|'), 10_000, () => read(0, 0, 2, 3));

    // Архив → Продажи: «Хлеб» через контекстное меню «Перенести в соседнюю панель».
    p = await pp(archive, 1, -1);
    await page.mouse.click(p.x, p.y);
    await page.mouse.click(p.x, p.y, { button: 'right' });
    await page.getByText('Перенести в соседнюю панель').click();
    await until(async () => (await read(0, 0, 2, 0)).map((r) => r[0]).join() === 'Товар,Яблоки,', 10_000, () => read(0, 0, 2, 0));
    p = await pp(sales, 0, 0);
    await page.mouse.click(p.x, p.y);
    await until(async () => (await read(0, 0, 3, 0)).map((r) => r[0]).join() === 'Товар,Груши,Сливы,Хлеб', 10_000, () => read(0, 0, 3, 0));

    // Одно Ctrl+Z в «Продажах» возвращает «Хлеб» и в «Архив».
    await page.keyboard.press('Control+z');
    await until(async () => (await read(0, 0, 3, 0)).map((r) => r[0]).join() === 'Товар,Груши,Сливы,', 10_000, () => read(0, 0, 3, 0));
    p = await pp(archive, 0, 0);
    await page.mouse.click(p.x, p.y);
    await until(async () => (await read(0, 0, 2, 0)).map((r) => r[0]).join() === 'Товар,Хлеб,Яблоки', 10_000, () => read(0, 0, 2, 0));
  });

  it('«Данные → Порядок столбцов…»: «Обратный порядок», затем Ctrl+Z', async () => {
    const p = await page.evaluate(() => {
      const h = (window as any).__perest;
      const i = h.panes.findIndex((x: any) => h.docs.find((d: any) => d.docId === x.docId).name === 'Продажи.xlsx');
      return h.pointOfPane(i, 0, 0);
    });
    await page.mouse.click(p.x, p.y);
    await headersBe('Товар,Цена,Кол-во,Сумма');
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'columnOrder'));
    await page.waitForSelector('[data-testid="column-order"]');
    await page.getByRole('button', { name: 'Обратный порядок' }).click();
    await page.click('[data-testid="column-order"] [data-testid="ok"]');
    await headersBe('Сумма,Кол-во,Цена,Товар');
    // Формулы пошли за столбцами: сумма по-прежнему 990 у «Груш».
    expect((await read(1, 0, 1, 0))[0][0]).toBe('990');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
  });

  it('«Данные → Переместить по условию…» на новый лист', async () => {
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'moveByCondition'));
    const dlg = page.locator('[data-testid="condition"]');
    await dlg.waitFor();
    await dlg.getByLabel('Столбец').selectOption('#B');
    await dlg.getByLabel('Условие').selectOption('gt');
    await dlg.getByLabel('Значение').fill('100');
    await dlg.getByLabel('Имя листа').fill('Дорогие');
    await dlg.getByTestId('ok').click();
    await until(async () => (await read(0, 0, 2, 0)).map((r) => r[0]).join() === 'Товар,Груши,', 10_000, () => read(0, 0, 2, 0));
    await page.keyboard.press('Control+z');
    await until(async () => (await read(0, 0, 2, 0)).map((r) => r[0]).join() === 'Товар,Груши,Сливы', 10_000, () => read(0, 0, 2, 0));
  });

  it('строка команд (Ctrl+K): встроенная команда выполняется сразу, журнал, «Отменить» в журнале', async () => {
    const p = await page.evaluate(() => {
      const h = (window as any).__perest;
      const i = h.panes.findIndex((x: any) => h.docs.find((d: any) => d.docId === x.docId).name === 'Продажи.xlsx');
      return h.pointOfPane(i, 0, 0);
    });
    await page.mouse.click(p.x, p.y);
    await headersBe('Товар,Цена,Кол-во,Сумма');
    await page.keyboard.press('Control+k');
    const input = page.getByTestId('command-input');
    await until(async () => (await page.evaluate(() => (document.activeElement as HTMLElement)?.dataset.testid)) === 'command-input');
    await input.fill('столбец C перед A');
    await input.press('Enter');
    await headersBe('Кол-во,Товар,Цена,Сумма');
    await until(async () => (await input.inputValue()) === '');
    const entry = page.getByTestId('log-entry').first();
    expect(await entry.innerText()).toMatch(/столбец C перед A[\s\S]*встроенная[\s\S]*Готово: Столбец/);
    await entry.getByRole('button', { name: 'Отменить' }).click();
    await headersBe('Товар,Цена,Кол-во,Сумма');
    // ↑ возвращает прошлую команду.
    await input.click();
    await input.press('ArrowUp');
    expect(await input.inputValue()).toBe('столбец C перед A');
    await input.fill('');
  });

  it('автодополнение названий столбцов и непонятая команда с примером', async () => {
    const input = page.getByTestId('command-input');
    await input.click();
    await input.pressSequentially('отсортируй по Су');
    await page.getByRole('option', { name: 'Сумма' }).waitFor();
    await input.press('Tab');
    await until(async () => (await input.inputValue()) === 'отсортируй по Сумма ');
    await input.fill('сделай красиво');
    await input.press('Enter');
    // Ключа ещё нет — программа показывает, куда его вписать; отказ возвращает к обычной подсказке.
    const connect = page.getByTestId('ai-connect');
    await connect.waitFor();
    expect(await connect.innerText()).toContain('сделай красиво');
    await page.screenshot({ path: join(resolve('tests-e2e/screens'), 'ai-connect.png') }).catch(() => undefined);
    await connect.getByRole('button', { name: 'Не сейчас' }).click();
    await page.getByText(/Пример похожей команды/).first().waitFor();
    expect(await input.inputValue()).toBe('сделай красиво'); // текст остаётся, чтобы его поправить
    await input.fill('');
  });

  it('рецепт: запись (Ctrl+Shift+R), сохранение, запуск командой «выполни рецепт …»', async () => {
    const input = page.getByTestId('command-input');
    await input.press('Escape'); // фокус — в таблицу
    await page.keyboard.press('Control+Shift+r');
    await page.getByText(/Идёт запись рецепта/).waitFor();
    await page.keyboard.press('Control+k');
    await input.fill('Цена в конец');
    await input.press('Enter');
    await headersBe('Товар,Кол-во,Сумма,Цена');
    await input.press('Escape');
    await page.keyboard.press('Control+Shift+r');
    const dlg = page.getByTestId('recipe-name');
    await dlg.waitFor();
    await dlg.getByRole('textbox').fill('Цена назад');
    await dlg.getByTestId('ok').click();
    await page.getByText(/Рецепт «Цена назад» сохранён/).waitFor();
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
    await page.keyboard.press('Control+k');
    await input.fill('выполни рецепт цена назад');
    await input.press('Enter');
    await headersBe('Товар,Кол-во,Сумма,Цена');
    await input.press('Escape');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
    // Окно «Рецепты» показывает сохранённый рецепт.
    await page.keyboard.press('Control+r');
    await page.getByTestId('recipe').filter({ hasText: 'Цена назад' }).waitFor();
    await page.getByTestId('recipes').getByTestId('ok').click();
  });

  it('образцы рецептов при первом запуске; справка команд вставляет пример в строку команд', async () => {
    await page.keyboard.press('Control+r');
    await page.getByTestId('recipe').filter({ hasText: 'Столбцы в обратном порядке' }).waitFor();
    // Запуск образца прямо из окна: столбцы в обратном порядке, Ctrl+Z возвращает.
    await page.getByTestId('recipe').filter({ hasText: 'Столбцы в обратном порядке' }).getByRole('button', { name: 'Выполнить' }).click();
    await headersBe('Сумма,Кол-во,Цена,Товар');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');

    await page.keyboard.press('Control+Shift+k');
    const help = page.getByTestId('command-help');
    await help.waitFor();
    await help.getByRole('button', { name: 'переверни строки' }).click();
    const input = page.getByTestId('command-input');
    expect(await input.inputValue()).toBe('переверни строки');
    await input.fill('Сумму на место 2');
    await input.press('Enter');
    await headersBe('Товар,Сумма,Цена,Кол-во');
    await input.press('Escape');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
  });

  it('ИИ: ключ через «Настройки → ИИ», согласие, включение (критерий 18 — ключ нигде открытым текстом)', async () => {
    await page.keyboard.press('Escape');
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'settings'));
    const dlg = page.getByTestId('settings');
    await dlg.waitFor();
    expect(await dlg.getByTestId('ai-enabled').isDisabled()).toBe(true); // без ключа включить нельзя
    await dlg.getByTestId('ai-key').fill(AI_KEY);
    await dlg.getByTestId('ai-save-key').click();
    await dlg.getByText('Ключ сохранён в зашифрованном виде').waitFor();
    expect(await dlg.getByTestId('ai-key').inputValue()).toBe(''); // в окне ключ не остаётся
    await dlg.getByTestId('ai-check-key').click();
    await dlg.getByText(/Ключ работает/).waitFor();
    await dlg.getByTestId('ai-enabled').click();
    await dlg.getByTestId('ai-consent').getByRole('button', { name: 'Понятно, включить' }).click();
    await until(() => dlg.getByTestId('ai-enabled').isChecked()); // согласие сохраняется асинхронно
    await dlg.getByTestId('ok').click();
    await until(async () => (await page.getByTestId('command-input').getAttribute('placeholder'))?.includes('уйдёт ИИ') ?? false);

    // Критерий 18: ключа нет открытым текстом ни в одном файле папки данных, в localStorage и в выводе программы.
    const files: string[] = [];
    const walk = (p: string) => {
      for (const f of readdirSync(p)) {
        const full = join(p, f);
        if (statSync(full).isDirectory()) walk(full);
        else files.push(full);
      }
    };
    walk(join(dir, 'userData'));
    expect(files.some((f) => f.endsWith('openrouter.key'))).toBe(true);
    for (const f of files) {
      let buf: Buffer;
      try {
        buf = readFileSync(f);
      } catch {
        // Занятые самим Chromium (EBUSY) — его служебные базы; наши файлы обязаны читаться.
        expect(/openrouter\.key|ai-settings\.json|recipes\.json/.test(f), f).toBe(false);
        continue;
      }
      for (const needle of [AI_KEY, Buffer.from(AI_KEY, 'utf16le').toString('latin1'), Buffer.from(AI_KEY).toString('base64')])
        expect(buf.toString('latin1').includes(needle), f).toBe(false);
    }
    const storage = await page.evaluate(() => JSON.stringify({ ...localStorage }));
    expect(storage).not.toContain(AI_KEY);
    expect(appOutput).not.toContain(AI_KEY);
    expect(await page.evaluate(() => document.documentElement.outerHTML)).not.toContain(AI_KEY);
    // Ключ ушёл только в заголовке запроса к OpenRouter («Проверить ключ»).
    expect(mock.requests.map((r) => r.path)).toEqual(['/api/v1/key']);
    expect(mock.requests[0].headers.authorization).toBe(`Bearer ${AI_KEY}`);
  });

  it('критерий 12: встроенная команда при включённом ИИ — ни одного обращения к OpenRouter', async () => {
    mock.reset();
    const input = page.getByTestId('command-input');
    await page.keyboard.press('Control+k');
    await input.fill('столбец D перед A');
    await input.press('Enter');
    await headersBe('Сумма,Товар,Цена,Кол-во');
    expect(mock.requests).toHaveLength(0);
    await input.press('Escape');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
  });

  it('критерий 13: команда ИИ выполняется сразу, отчёт в журнале «ИИ: модель», одно Ctrl+Z откатывает', async () => {
    mock.reset();
    mock.replies.push(toolReply([['moveColumns', { columns: ['Цена'], target: { after: 'Кол-во' } }]], 0.00042));
    const input = page.getByTestId('command-input');
    await page.keyboard.press('Control+k');
    await input.fill('деньги за штуку покажи следом за числом штук');
    await input.press('Enter');
    await headersBe('Товар,Кол-во,Цена,Сумма');
    const entry = page.getByTestId('log-entry').first();
    await until(async () => /ИИ: mock\/model/.test(await entry.innerText()));
    const text = await entry.innerText();
    expect(text).toContain('Столбец «Цена» перемещён после «Кол-во»');
    expect(text).toContain('стоимость $0.00042');
    expect(await page.locator('[role=dialog]').count()).toBe(0); // никаких «Вы уверены?»
    expect(mock.chats).toHaveLength(1);
    await input.press('Escape');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
  });

  it('критерий 19: нет интернета — «Нет подключения к интернету» и подсказка; встроенные команды работают', async () => {
    mock.reset();
    mock.offline = true;
    const input = page.getByTestId('command-input');
    await page.keyboard.press('Control+k');
    await input.fill('сгруппируй все столбцы с ценами в конце');
    await input.press('Enter');
    const entry = page.getByTestId('log-entry').first();
    await until(async () => /Нет подключения к интернету[\s\S]*Пример похожей команды/.test(await entry.innerText()));
    await headersBe('Товар,Цена,Кол-во,Сумма');
    await input.fill('Цена в конец');
    await input.press('Enter');
    await headersBe('Товар,Кол-во,Сумма,Цена');
    await input.press('Escape');
    await page.keyboard.press('Control+z');
    await headersBe('Товар,Цена,Кол-во,Сумма');
    mock.offline = false;
  });

  it('«Остановить»: команда ИИ прерывается, ничего не меняется', async () => {
    mock.reset();
    mock.replies.push({ ...toolReply([['moveColumns', { columns: ['Цена'], target: 'end' }]]), delay: 5000 });
    const input = page.getByTestId('command-input');
    await page.keyboard.press('Control+k');
    await input.fill('убери цену подальше');
    await input.press('Enter');
    await page.getByTestId('command-stop').click();
    const entry = page.getByTestId('log-entry').first();
    await until(async () => /Команда остановлена — ничего не изменено/.test(await entry.innerText()));
    await headersBe('Товар,Цена,Кол-во,Сумма');
    await input.press('Escape');
  });

  it('справка (F1): инструкция внутри программы, поиск находит раздел про SmartScreen, Esc закрывает', async () => {
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'help'));
    const help = page.getByTestId('help');
    await until(() => help.isVisible());
    const body = page.getByTestId('help-body');
    await until(async () => /Как читать эту инструкцию/.test(await body.innerText()));
    await page.getByTestId('help-search').fill('SmartScreen');
    await until(async () => /Выполнить в любом случае/.test(await body.innerText()));
    const shots = resolve('tests-e2e/screens');
    mkdirSync(shots, { recursive: true });
    await page.screenshot({ path: join(shots, 'help.png') });
    await page.keyboard.press('Escape');
    await until(async () => !(await help.isVisible()));
  });

  it('«Справка → Открыть учебный файл Демо.xlsx»: копия в папке данных открывается на новой вкладке', async () => {
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'openDemo'));
    await headersBe('Дата,Клиент,Товар,Цена');
    expect(readdirSync(join(dir, 'userData'))).toContain('Демо.xlsx');
  });

  it('«Данные → Перенести значения по ключу…»: из файла Т1 в файл Т9 только в пустые ячейки, предпросмотр, Ctrl+Z', async () => {
    const head = ['Місце зберігання', 'Назва', 'Начало', 'Приход'];
    const mk = async (name: string, rows: unknown[][]) => {
      const f = join(dir, name);
      const b = new ExcelJS.Workbook();
      b.addWorksheet('Замовлення').addRows([head, ...rows]);
      await b.xlsx.writeFile(f);
      return f;
    };
    const t1 = await mk('Т1.xlsx', [['A1', 'x', 1, 4], ['A2', 'y', 2, null], ['A3', 'z', 3, 6], ['A4', 'w', 1, 8]]);
    const t9 = await mk('Т9.xlsx', [['A3', 'z', 0, null], ['A1', 'x', 9, 7], ['A2', 'y', 0, null], ['A4', 'w', 0, null]]);
    for (const f of [t1, t9]) {
      await app.evaluate(({ BrowserWindow }, x) => BrowserWindow.getAllWindows()[0].webContents.send('open-path', x), f);
      await headersBe('Місце зберігання,Назва,Начало,Приход');
      await until(async () => (await read(1, 0, 1, 0))[0][0] === (f === t1 ? 'A1' : 'A3'), 10_000, () => read(1, 0, 1, 0));
    }
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'transferByKey'));
    const dlg = page.locator('[data-testid="key-transfer"]');
    await dlg.waitFor();
    const from = dlg.getByLabel('Откуда');
    await from.selectOption((await from.locator('option', { hasText: 'Т1.xlsx' }).first().getAttribute('value'))!);
    const preview = dlg.getByTestId('key-preview');
    await until(async () => /Будет записано значений: 2 \(строк: 2\)/.test(await preview.innerText()), 10_000, () => preview.innerText());
    // Общие столбцы: «Назва» (4 занятых), «Начало» (4 занятых) и «Приход» (A1 уже занят) — всего 9 не тронуто.
    expect(await preview.innerText()).toMatch(/Занятых ячеек не тронуто: 9/);
    await page.screenshot({ path: join(resolve('tests-e2e/screens'), 'key-transfer.png') }).catch(() => undefined);
    await dlg.getByTestId('ok').click();
    await page.getByText(/перенесено значений: 2/).first().waitFor();
    await until(async () => (await read(1, 3, 4, 3)).map((r) => r[0]).join() === '6,7,,8', 10_000, () => read(1, 3, 4, 3));
    // Источник не менялся, одно Ctrl+Z возвращает Т9.
    await page.keyboard.press('Control+z');
    await until(async () => (await read(1, 3, 4, 3)).map((r) => r[0]).join() === ',7,,', 10_000, () => read(1, 3, 4, 3));
  });

  it('строка команд: «переместить с магазина Т1 в магазин Т9 товары туда, где пустая ячейка» между двумя файлами, Ctrl+Z', async () => {
    // После прошлого теста открыты Т1 и Т9, активен Т9: Приход = «, 7, , ».
    expect((await read(1, 3, 4, 3)).map((r) => r[0]).join()).toBe(',7,,');
    await page.keyboard.press('Control+k');
    const input = page.getByTestId('command-input');
    await until(async () => (await page.evaluate(() => (document.activeElement as HTMLElement)?.dataset.testid)) === 'command-input');
    await input.fill('переместить с магазина Т1 в магазин Т9 товары туда, где пустая ячейка');
    await input.press('Enter');
    await until(async () => (await read(1, 3, 4, 3)).map((r) => r[0]).join() === '6,7,,8', 10_000, () => read(1, 3, 4, 3));
    const entry = page.getByTestId('log-entry').first();
    await until(async () => /перенесено значений: 2/.test(await entry.innerText()), 10_000, () => entry.innerText());
    // Одно действие отменяет перенос в обоих файлах.
    await entry.getByRole('button', { name: 'Отменить' }).click();
    await until(async () => (await read(1, 3, 4, 3)).map((r) => r[0]).join() === ',7,,', 10_000, () => read(1, 3, 4, 3));
    await input.fill('');
  });

  it('ИИ переносит значения между файлами: структура второго файла в запросе, без значений; Ctrl+Z возвращает оба файла', async () => {
    mock.reset();
    mock.replies.push(toolReply([['transferBetweenFiles', { from: { file: 'Т1.xlsx' }, columns: ['Приход'], move: false }]], 0.0005));
    expect((await read(1, 3, 4, 3)).map((r) => r[0]).join()).toBe(',7,,');
    const input = page.getByTestId('command-input');
    await page.keyboard.press('Control+k');
    await input.fill('подкинь недостающие приходы из первого магазина');
    await input.press('Enter');
    await until(async () => (await read(1, 3, 4, 3)).map((r) => r[0]).join() === '6,7,,8', 15_000, () => read(1, 3, 4, 3));
    const entry = page.getByTestId('log-entry').first();
    await until(async () => /ИИ: mock\/model/.test(await entry.innerText()), 10_000, () => entry.innerText());
    // В запросе — имя второго файла и структура его листа (значения чужого файла проверяет модульный тест).
    const sent = JSON.stringify(mock.chats[0].json);
    expect(sent).toContain('otherFiles');
    expect(sent).toContain('Т1.xlsx');
    await entry.getByRole('button', { name: 'Отменить' }).click();
    await until(async () => (await read(1, 3, 4, 3)).map((r) => r[0]).join() === ',7,,', 10_000, () => read(1, 3, 4, 3));
    await input.fill('');
  });

  it('меню «Данные»: окна новых перемещений открываются и закрываются по Esc', async () => {
    for (const [cmd, id] of [
      ['moveDuplicates', 'move-duplicates'],
      ['moveBlankRows', 'move-blank-rows'],
      ['moveRowsToSheet', 'rows-to-sheet'],
      ['splitByCount', 'split-by-count'],
      ['fillDown', 'fill-down'],
    ] as const) {
      await app.evaluate(({ BrowserWindow }, c) => BrowserWindow.getAllWindows()[0].webContents.send('menu', c), cmd);
      const dlg = page.locator(`[data-testid="${id}"]`);
      await dlg.waitFor({ timeout: 10_000 });
      await page.keyboard.press('Escape');
      await dlg.waitFor({ state: 'detached', timeout: 10_000 });
    }
  });

  it('подсказки: наведение на кнопку панели показывает карточку с клавишами, уход мыши прячет её', async () => {
    const tip = page.getByTestId('tip');
    await page.locator('[data-cmd="recipes"]').hover();
    await tip.filter({ hasText: 'Ctrl+R' }).waitFor({ timeout: 5_000 });
    expect(await tip.textContent()).toContain('Ctrl+R');
    expect(await tip.textContent()).toContain('Как с этим работать');
    await page.mouse.move(600, 300);
    await tip.waitFor({ state: 'detached', timeout: 5_000 });
    // Недоступная кнопка тоже объясняет себя, пока мышь над ней.
    const disabled = page.locator('.toolbar [data-cmd]:disabled').first();
    if ((await disabled.count()) > 0) {
      await disabled.hover();
      await tip.waitFor({ timeout: 5_000 });
      await page.mouse.move(600, 300);
      await tip.waitFor({ state: 'detached', timeout: 5_000 });
    }
  });

  it('подсказки: над таблицей карточка тоже появляется и прячется', async () => {
    const tip = page.getByTestId('tip');
    const head = await point(0, 1);
    await page.mouse.move(head.x, head.y);
    await tip.waitFor({ timeout: 5_000 });
    const inCell = (await tip.textContent()) ?? '';
    await page.keyboard.press('Shift'); // любая клавиша прячет карточку
    await tip.waitFor({ state: 'detached', timeout: 5_000 });
    expect(inCell.length).toBeGreaterThan(20);
  });

  it('кнопка «Данные ▾» открывает меню с подсказками, Esc закрывает', async () => {
    await page.getByTestId('data-menu').click();
    const menu = page.getByTestId('context-menu');
    await menu.waitFor();
    expect(await menu.getByRole('menuitem').count()).toBeGreaterThan(8);
    await menu.locator('[role="menuitem"]:not([disabled])').first().hover();
    await page.getByTestId('tip').waitFor({ timeout: 5_000 });
    await page.keyboard.press('Escape');
    await menu.waitFor({ state: 'detached' });
  });

  it('«?» в окне «Рецепты» держит карточку до щелчка мимо', async () => {
    await page.keyboard.press('Control+r');
    const dlg = page.getByTestId('recipes');
    await dlg.waitFor();
    await dlg.locator('.help-dot').first().click();
    const tip = page.getByTestId('tip');
    await tip.waitFor({ timeout: 5_000 });
    await page.waitForTimeout(900); // закреплённая карточка не пропадает сама
    expect(await tip.count()).toBe(1);
    await dlg.locator('h2').click({ position: { x: 2, y: 2 } });
    await tip.waitFor({ state: 'detached', timeout: 5_000 });
    await dlg.getByTestId('ok').click();
  });

  it('настройка «Показывать подсказки при наведении мыши» выключает карточки, но «?» работает', async () => {
    const tip = page.getByTestId('tip');
    const setTips = async (on: boolean) => {
      await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'settings'));
      const dlg = page.getByTestId('settings');
      await dlg.waitFor();
      await dlg.getByTestId('setting-tips').setChecked(on);
      await dlg.getByTestId('ok').click();
      await dlg.waitFor({ state: 'detached' });
      await until(() => page.evaluate((expected) => JSON.parse(localStorage.getItem('settings') ?? '{}').tips === expected, on));
    };
    await setTips(false);
    await page.locator('[data-cmd="recipes"]').hover();
    await page.waitForTimeout(1_000);
    expect(await tip.count()).toBe(0);
    await page.mouse.move(600, 300);
    await page.keyboard.press('Control+r');
    const dlg = page.getByTestId('recipes');
    await dlg.waitFor();
    await dlg.locator('.help-dot').first().click();
    await tip.waitFor({ timeout: 5_000 });
    await dlg.locator('h2').click({ position: { x: 2, y: 2 } });
    await dlg.getByTestId('ok').click();
    await setTips(true);
    await page.bringToFront();
    await page.locator('[data-cmd="recipes"]').hover();
    await tip.filter({ hasText: 'Ctrl+R' }).waitFor({ timeout: 5_000 });
    await page.mouse.move(600, 300);
  });

  it('каталог образцов: сотни рецептов, поиск, отметка и «Добавить выбранные»', async () => {
    await page.keyboard.press('Control+r');
    const recipes = page.getByTestId('recipes');
    await recipes.waitFor();
    await recipes.getByTestId('open-catalog').click();
    const cat = page.getByTestId('catalog');
    await cat.waitFor();
    const items = cat.getByTestId('catalog-item');
    expect(await items.count()).toBeGreaterThan(400);
    await cat.getByTestId('catalog-search').fill('дубликаты');
    await until(async () => (await items.count()) < 100, 5_000);
    const found = await items.count();
    expect(found).toBeGreaterThan(3);
    // Отмечаем первый ещё не добавленный рецепт и добавляем его.
    const free = async () => Number(/Ещё не добавлено: (\d+)/.exec((await cat.getByTestId('catalog-count').textContent()) ?? '')?.[1]);
    const freeBefore = await free();
    expect(freeBefore).toBeGreaterThan(0);
    const first = items.filter({ hasNot: page.locator('input:disabled') }).first();
    const name = (await first.locator('.catalog-name').textContent()) ?? '';
    expect(name.length).toBeGreaterThan(3);
    await first.locator('input[type="checkbox"]').check();
    const add = cat.getByTestId('catalog-add');
    expect(await add.isEnabled()).toBe(true);
    await add.click();
    await until(async () => (await free()) === freeBefore - 1, 5_000);
    expect(await add.isDisabled()).toBe(true);
    await cat.getByRole('button', { name: '← К моим рецептам' }).click();
    await recipes.getByTestId('recipe').filter({ hasText: name }).waitFor();
    await recipes.getByTestId('ok').click();
  });

  it('составной ключ в окне переноса: ручная пара столбцов, примеры и отмена', async () => {
    const sourcePath = join(dir, 'Размеры Т1.xlsx');
    const targetPath = join(dir, 'Размеры Т9.xlsx');
    const source = new ExcelJS.Workbook();
    source.addWorksheet('Склад').addRows([
      ['Артикул', 'Размер', 'Остаток'], ['А1', 'Большой', 18], ['А1', 'Малый', 4], ['А2', 'Один', 3], ['А2', 'Один', 9],
    ]);
    const target = new ExcelJS.Workbook();
    target.addWorksheet('Приход').addRows([['Код', 'Размер', 'Приход'], ['А1', 'Малый', null], ['А1', 'Большой', null], ['А2', 'Один', null]]);
    await source.xlsx.writeFile(sourcePath);
    await target.xlsx.writeFile(targetPath);
    for (const f of [sourcePath, targetPath]) {
      await app.evaluate(({ BrowserWindow }, path) => BrowserWindow.getAllWindows()[0].webContents.send('open-path', path), f);
      const expected = f === sourcePath ? 'Артикул' : 'Код';
      await until(async () => (await headers())[0] === expected);
    }

    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'transferByKey'));
    const dlg = page.getByTestId('key-transfer');
    const from = dlg.getByLabel('Откуда');
    await from.selectOption((await from.locator('option', { hasText: 'Размеры Т1.xlsx' }).getAttribute('value'))!);
    await dlg.getByLabel('Ключ там', { exact: true }).selectOption('#A');
    await dlg.getByLabel('Ключ здесь', { exact: true }).selectOption('#A');
    await dlg.getByRole('button', { name: 'Добавить столбец к ключу' }).click();
    expect(await dlg.getByTestId('ok').isDisabled()).toBe(true);
    await dlg.getByLabel('Ключ 2 в источнике').selectOption('#B');
    await dlg.getByLabel('Ключ 2 в получателе').selectOption('#B');
    await dlg.getByRole('radio', { name: 'Сопоставить столбцы вручную' }).check();
    await dlg.getByLabel('Столбец источника 1').selectOption('#C');
    await dlg.getByLabel('Столбец получателя 1').selectOption('#C');
    await dlg.getByRole('checkbox', { name: 'Пропускать повторяющиеся ключи' }).check();
    await dlg.getByText('Строк пропущено из-за повторяющихся ключей: 2.').waitFor();
    await dlg.getByText('Примеры изменений', { exact: true }).click();
    expect(await dlg.locator('.key-preview-examples tbody tr').allTextContents()).toEqual(['C2C318', 'C3C24']);
    await dlg.getByTestId('ok').click();
    await until(async () => (await read(1, 2, 2, 2)).flat().join() === '4,18');
    await page.keyboard.press('Control+z');
    await until(async () => (await read(1, 2, 2, 2)).flat().join() === ',');
  });

  it('добавление только новых активных позиций из другой книги с предпросмотром, команда даёт тот же результат', async () => {
    const files = [
      { name: 'Поставщик.xlsx', rows: [['N1', 'Активен', 12, 'Чай'], ['A1', 'Активен', 90, 'Чай'], ['N2', 'Архив', 99, 'Кофе']] },
      { name: 'Получатель.xlsx', rows: [['A1', 'Есть', 5, 'Чай']] },
    ];
    for (const file of files) {
      const path = join(dir, file.name);
      const b = new ExcelJS.Workbook();
      b.addWorksheet('Товары').addRows([['Артикул', 'Статус', 'Приход', 'Категория'], ...file.rows]);
      await b.xlsx.writeFile(path);
      await app.evaluate(({ BrowserWindow }, f) => BrowserWindow.getAllWindows()[0].webContents.send('open-path', f), path);
      await until(async () => (await read(1, 0, 1, 0))[0][0] === file.rows[0][0]);
    }
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'transferByKey'));
    const dlg = page.getByTestId('key-transfer');
    const source = dlg.getByLabel('Откуда');
    await source.selectOption((await source.locator('option', { hasText: 'Поставщик.xlsx' }).getAttribute('value'))!);
    await dlg.getByRole('radio', { name: 'Добавить только отсутствующие позиции' }).check();
    const filter = dlg.getByTestId('key-source-filter');
    await filter.getByRole('button', { name: 'Добавить условие' }).click();
    await filter.getByLabel('Столбец', { exact: true }).selectOption('#B');
    await filter.getByLabel('Значение', { exact: true }).fill('Активен');
    const preview = dlg.getByTestId('key-preview');
    await preview.getByText('Строк источника пропущено по условиям: 1.').waitFor();
    expect(await preview.innerText()).toContain('Строк с уже существующим ключом пропущено: 1.');
    await dlg.getByTestId('ok').click();
    const result = () => read(1, 0, 3, 2);
    const expected = [['A1', 'Есть', '5'], ['N1', 'Активен', '12'], ['', '', '']];
    await until(async () => JSON.stringify(await result()) === JSON.stringify(expected), 10_000, result);
    await page.keyboard.press('Control+z');
    await until(async () => (await result())[1][0] === '');
    const command = page.getByTestId('command-input');
    await page.keyboard.press('Control+k');
    await command.fill('добавь только отсутствующие позиции из файла Поставщик в файл Получатель по Артикулу, если в источнике Статус равен Активен');
    await command.press('Enter');
    await until(async () => JSON.stringify(await result()) === JSON.stringify(expected), 10_000, result);
  });

  it('сверка без изменений, отчёт, перераспределение 20 + 3 и общая отмена', async()=>{
    for(const n of [20,3]){
      const b=new ExcelJS.Workbook();
      const sheet=b.addWorksheet('Остатки');
      sheet.addRows([['Артикул','Остаток','Товар'],['А019',n,'Чай']]);
      if (n === 20) sheet.addRow(['Б020', 7, 'Кофе']);
      const path=join(dir,'Остатки '+n+'.xlsx');
      await b.xlsx.writeFile(path);
      await app.evaluate(({ BrowserWindow }, f) => BrowserWindow.getAllWindows()[0].webContents.send('open-path', f), path);
      await until(async()=>(await read(1,1,1,1))[0][0]===String(n));
    }
    const menu=async(name:string)=>app.evaluate(({BrowserWindow},cmd)=>BrowserWindow.getAllWindows()[0].webContents.send('menu',cmd),name);
    const dlg=page.getByTestId('key-transfer');
    const pick=async()=>{
      const from=dlg.getByLabel('Откуда');
      await from.selectOption((await from.locator('option',{hasText:'Остатки 20.xlsx'}).getAttribute('value'))!);
    };
    await menu('reconcile');
    await pick();
    await dlg.getByTestId('review-filter').selectOption('quantity');
    await dlg.getByTestId('review').getByText('А019').waitFor();
    const path=join(dir,'Сверка.xlsx');
    await app.evaluate(({dialog},filePath)=>{
      const prev=dialog.showSaveDialog;
      dialog.showSaveDialog=async()=>{dialog.showSaveDialog=prev;return {canceled:false,filePath};};
    },path);
    await dlg.getByTestId('export-plan').click();
    await dlg.getByText('Отчёт сохранён').waitFor();
    const review=new ExcelJS.Workbook();
    await review.xlsx.readFile(path);
    expect(review.worksheets[1].getCell('A2').value).toBe('А019');
    await dlg.getByTestId('ok').click();
    expect((await read(1,1,1,1))[0][0]).toBe('3');
    await menu('stock');
    await pick();
    const rule=dlg.getByTestId('stock-rule');
    await rule.getByLabel('Остаток у источника').selectOption('#B');
    await rule.getByLabel('Остаток у получателя').selectOption('#B');
    await rule.getByLabel('Количество или уровень').fill('5');
    await dlg.getByTestId('ok').click();
    await until(async()=>(await read(1,1,1,1))[0][0]==='8');
    for (const [filter, key] of [['success', 'А019'], ['skipped', 'Б020']]) {
      const result = join(dir, `Перенос-${filter}.xlsx`);
      await menu('lastReport');
      const reportDialog = page.getByTestId('last-report');
      await reportDialog.getByLabel('Отбор строк отчёта').selectOption(filter);
      await app.evaluate(({dialog},filePath)=>{
        const previous=dialog.showSaveDialog;
        dialog.showSaveDialog=async()=>{dialog.showSaveDialog=previous;return {canceled:false,filePath};};
      }, result);
      await reportDialog.getByTestId('ok').click();
      await until(async()=>readdirSync(dir).includes(`Перенос-${filter}.xlsx`));
      const report = await new ExcelJS.Workbook().xlsx.readFile(result);
      expect(report.worksheets[1].rowCount).toBe(2);
      expect(report.worksheets[1].getCell('A2').value).toBe(key);
      expect(report.worksheets[3].rowCount).toBe(filter === 'success' ? 2 : 1);
      if (filter === 'success') expect(report.worksheets[3].getCell('I2').value).toBe(8);
    }
    const copy=join(dir,'После пополнения.xlsx');
    await app.evaluate(({dialog},filePath)=>{
      const prev=dialog.showSaveDialog;
      dialog.showSaveDialog=async()=>{dialog.showSaveDialog=prev;return {canceled:false,filePath};};
    },copy);
    await menu('saveAs');
    await until(async()=>readdirSync(dir).includes('После пополнения.xlsx'));
    const check=new ExcelJS.Workbook();
    await check.xlsx.readFile(copy);
    expect(check.worksheets[0].getCell('B2').value).toBe(8);
    await check.xlsx.readFile(join(dir,'Остатки 3.xlsx'));
    expect(check.worksheets[0].getCell('B2').value).toBe(3);
    await page.keyboard.press('Control+z');
    await until(async()=>(await read(1,1,1,1))[0][0]==='3');
    await app.evaluate(({BrowserWindow},f)=>BrowserWindow.getAllWindows()[0].webContents.send('open-path',f),copy);
    await until(async()=>(await read(1,1,1,1))[0][0]==='8');
    await menu('selective');
    await page.getByTestId('selective').waitFor();
    await page.keyboard.press('Escape');
  });
  it('в окне не было ошибок JavaScript', () => {
    expect(pageErrors).toEqual([]);
  });

  it('скриншот окна', async () => {
    const shots = resolve('tests-e2e/screens');
    mkdirSync(shots, { recursive: true });
    await page.screenshot({ path: join(shots, 'main.png') });
  });
});
