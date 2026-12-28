// Свои слова в настоящем окне: ключ OpenRouter по требованию, заготовки, «Мои слова», выученное у ИИ.
import { existsSync, mkdirSync, mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { _electron as electron, type ElectronApplication, type Page } from 'playwright';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { TEMPLATE_COMMANDS } from '../src/shared/commands';
import { MockOpenRouter, textReply, toolReply } from '../tests/mock-openrouter';

const mock = new MockOpenRouter();
const dir = mkdtempSync(join(tmpdir(), 'perest-words-'));
const userData = join(dir, 'userData');
const shots = resolve('tests-e2e/screens');
const errors: string[] = [];
const START = 'Дата,Клиент,Товар,Цена,Количество,Сумма,Статус,Комментарий';
const FIRST = 'Сумма,Дата,Клиент,Товар,Цена,Количество,Статус,Комментарий';
let app: ElectronApplication;
let page: Page;

const headers = async () => ((await page.evaluate(() => (window as any).__perest.read(0, 0, 0, 7))) as string[][])[0]?.join();
async function until(check: () => Promise<boolean>, what: string) {
  const end = Date.now() + 10_000;
  while (Date.now() < end) {
    if (await check().catch(() => false)) return;
    await page.waitForTimeout(50);
  }
  await page.screenshot({ path: join(shots, 'fail-words.png') }).catch(() => undefined);
  throw new Error(`не дождались: ${what}; строка состояния: ${await page.getByTestId('status-msg').innerText()}`);
}
const headersBe = (s: string) => until(async () => (await headers()) === s, s);
const say = async (text: string) => {
  const input = page.getByTestId('command-input');
  await until(() => input.isEnabled(), 'строка команд свободна');
  await input.fill(text);
  await input.press('Enter');
};
const undo = async () => {
  // Прямо из строки команд, как написано в инструкции.
  await until(() => page.getByTestId('command-input').isEnabled(), 'строка команд свободна');
  await page.getByTestId('command-input').click();
  await page.keyboard.press('Control+z');
  await headersBe(START);
};
/** Окно целиком помещается на экране, и в нём нет горизонтальной прокрутки. */
const fits = async (id: string) => {
  const r = await page.getByTestId(id).evaluate((el) => {
    const b = el.getBoundingClientRect();
    return { in: b.left >= 0 && b.top >= 0 && b.right <= innerWidth && b.bottom <= innerHeight, wide: el.scrollWidth - el.clientWidth };
  });
  expect(r, id).toEqual({ in: true, wide: 0 });
};

beforeAll(async () => {
  mkdirSync(userData);
  mkdirSync(shots, { recursive: true });
  const url = await mock.start();
  const { OPENROUTER_API_KEY: _ignored, ...env } = process.env;
  const exe = process.env.PEREST_E2E_EXE;
  app = await electron.launch({
    ...(exe ? { executablePath: exe, args: [] } : { args: [resolve('out/main/index.js')] }),
    env: { ...env, PEREST_OPEN: resolve('resources/demo/Демо.xlsx'), PEREST_USERDATA: userData, PEREST_OPENROUTER_URL: url },
  });
  page = await app.firstWindow();
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setIgnoreMouseEvents(true));
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('console', (m) => m.type() === 'error' && errors.push(m.text()));
  await headersBe(START);
});
afterAll(async () => {
  await app?.evaluate(({ app: a }) => a.exit(0)).catch(() => undefined);
  await app?.close().catch(() => undefined);
  await mock.stop();
});

describe('Свои слова', () => {
  it('заготовка: выбрать, проверить, выполнить, отменить', async () => {
    await page.keyboard.press('Control+t');
    const dlg = page.getByTestId('templates');
    await dlg.waitFor();
    await dlg.getByTestId('template').filter({ hasText: 'Столбцы в начало или в конец' }).click();
    await dlg.getByLabel('Какие столбцы').selectOption('Сумма');
    await dlg.getByLabel('Куда').selectOption('в начало');
    expect(await dlg.getByTestId('template-command').innerText()).toBe('столбцы «Сумма» в начало');
    await dlg.getByRole('button', { name: 'Что произойдёт' }).click();
    await dlg.getByTestId('template-note').waitFor();
    expect(await headers()).toBe(START);
    await page.screenshot({ path: join(shots, 'templates.png') });
    await fits('templates');
    await dlg.getByTestId('ok').click();
    await headersBe(FIRST);
    await undo();
  });

  it('поиск по заготовкам и вставка в строку команд', async () => {
    await page.getByTestId('open-templates').click();
    const dlg = page.getByTestId('templates');
    await dlg.getByTestId('template-search').fill('обратном');
    await until(async () => (await dlg.getByTestId('template').count()) < 5, 'список сократился');
    await dlg.getByTestId('template').first().click();
    const text = await dlg.getByTestId('template-command').innerText();
    await dlg.getByRole('button', { name: 'Вставить в строку команд' }).click();
    expect(await page.getByTestId('command-input').inputValue()).toBe(text);
  });

  it('меню «Таблица» и «Расстановка»: каждый пункт открывает свою заготовку с готовой командой', async () => {
    const seen = new Set<string>();
    for (const cmd of Object.keys(TEMPLATE_COMMANDS)) {
      await app.evaluate(({ BrowserWindow }, c) => BrowserWindow.getAllWindows()[0].webContents.send('menu', c), cmd);
      const dlg = page.getByTestId('templates');
      await dlg.waitFor();
      seen.add(await dlg.locator('[data-testid="template"].current').innerText());
      await fits('templates');
      if (cmd === 'topRows') await page.screenshot({ path: join(shots, 'table-menu.png') });
      await page.keyboard.press('Escape');
      await dlg.waitFor({ state: 'detached' });
    }
    expect(seen.size).toBe(Object.keys(TEMPLATE_COMMANDS).length);
    expect(await headers()).toBe(START);
  });

  it('меню «Расстановка»: раздать строки поровну — новые листы, одно Ctrl+Z убирает их', async () => {
    const sheets = () => page.locator('.sheet-tabs [role="tab"]').allInnerTexts();
    const before = await sheets();
    // В непустой строке команд Ctrl+Z правит её текст, а не таблицу.
    await page.getByTestId('command-input').fill('');
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.send('menu', 'dealRows'));
    const dlg = page.getByTestId('templates');
    await dlg.waitFor();
    await page.screenshot({ path: join(shots, 'arrange-menu.png') });
    await dlg.getByRole('button', { name: 'Выполнить' }).click();
    await until(async () => (await page.getByText('Часть 3', { exact: true }).count()) > 0, 'появились три листа');
    await undo();
    await until(async () => (await page.getByText('Часть 3', { exact: true }).count()) === 0, 'листы исчезли');
    expect(await sheets()).toEqual(before);
    expect(await headers()).toBe(START);
  });

  it('живая речь с опечаткой и пожеланием — без ИИ', async () => {
    for (const text of ['хочу чтобы сумма стояла первой', 'перенисти стлбец сумма в самое начало']) {
      await say(text);
      await headersBe(FIRST);
      await undo();
    }
    expect(mock.requests).toHaveLength(0);
  });

  it('«Мои слова»: научить в окне, проверить, выполнить, забыть словами', async () => {
    await page.keyboard.press('Control+Shift+t');
    const dlg = page.getByTestId('phrases');
    await dlg.waitFor();
    await dlg.getByTestId('phrase-text').fill('деньги вперёд');
    await dlg.getByTestId('phrase-command').fill('Сумма в начало');
    await dlg.getByTestId('phrase-check').click();
    await until(async () => (await dlg.getByTestId('phrase-note').innerText()).startsWith('Программа поймёт'), 'проверка фразы');
    await dlg.getByTestId('phrase-save').click();
    await dlg.getByTestId('phrase').filter({ hasText: 'деньги вперёд' }).waitFor();
    await page.screenshot({ path: join(shots, 'phrases.png') });
    await fits('phrases');
    await dlg.getByTestId('ok').click();
    await say('деньги вперёд');
    await headersBe(FIRST);
    await undo();
    // Подсказывается целой фразой.
    await page.getByTestId('command-input').pressSequentially('деньги');
    await page.getByRole('option', { name: 'деньги вперёд' }).click();
    expect(await page.getByTestId('command-input').inputValue()).toBe('деньги вперёд');
    await say('забудь деньги вперёд');
    await until(async () => (await page.getByTestId('status-msg').innerText()).includes('Забыл'), 'фраза забыта');
  });

  it('ушли из строки команд и сразу вернулись — подсказки не пропадают', async () => {
    const input = page.getByTestId('command-input');
    await input.fill('');
    await input.evaluate((el: HTMLInputElement) => { el.focus(); el.blur(); el.focus(); });
    await input.pressSequentially('Цена после Кол');
    await page.waitForTimeout(300); // дольше задержки закрытия
    await page.getByRole('option', { name: 'Количество' }).waitFor({ timeout: 2000 });
    await input.press('Tab');
    expect(await input.inputValue()).toBe('Цена после Количество ');
    await input.fill('');
  });

  it('действия программы словами: «заготовки», «отмени», «повтори»', async () => {
    await say('Сумма в начало');
    await headersBe(FIRST);
    await say('отмени');
    await headersBe(START);
    await say('повтори');
    await headersBe(FIRST);
    await undo();
    await say('заготовки');
    await page.getByTestId('templates').waitFor();
    await page.keyboard.press('Escape');
  });

  it('непонятая фраза → окно ключа; плохой ключ не сохраняется; хороший — команда выполняется сама', async () => {
    mock.reset();
    await say('деньги хочу видеть самыми первыми');
    const dlg = page.getByTestId('ai-connect');
    await dlg.waitFor();
    await page.screenshot({ path: join(shots, 'ai-connect.png') });
    await fits('ai-connect');
    expect(mock.requests).toHaveLength(0); // до согласия ничего не отправлено
    expect(await dlg.getByTestId('ok').isDisabled()).toBe(true);

    await dlg.getByTestId('connect-key').fill('bad');
    await dlg.getByTestId('ok').click();
    await until(async () => (await dlg.getByTestId('connect-status').innerText()).includes('ключ') && dlg.getByTestId('ok').isEnabled(), 'отказ');
    expect(existsSync(join(userData, 'openrouter.key'))).toBe(false);
    expect(mock.chats).toHaveLength(0);

    mock.replies.push(toolReply([['moveColumns', { columns: ['Сумма'], target: 'start' }]]));
    await dlg.getByTestId('connect-key').fill('sk-or-v1-e2e-words');
    await dlg.getByTestId('ok').click();
    await headersBe(FIRST);
    expect(existsSync(join(userData, 'openrouter.key'))).toBe(true);
    expect(mock.chats).toHaveLength(1);
    expect(mock.chats[0].json!.model).toBe('anthropic/claude-haiku-5.5');
  });

  it('«Запомнить мои слова»: выученная у ИИ фраза дальше работает без интернета', async () => {
    await page.getByTestId('log-learn').first().click();
    await until(async () => (await page.getByTestId('status-msg').innerText()).includes('Запомнил'), 'фраза запомнена');
    await undo();
    mock.reset();
    await say('деньги хочу видеть самыми первыми');
    await headersBe(FIRST);
    expect(mock.requests).toHaveLength(0);
    await undo();
  });

  it('ИИ переспросил — ответ в той же строке продолжает разговор', async () => {
    mock.reset();
    mock.replies.push(textReply('Какой столбец поставить первым: Цена или Сумма?'), toolReply([['moveColumns', { columns: ['Сумма'], target: 'start' }]]));
    await say('денежное поле хочу видеть раньше других');
    await until(async () => (await page.getByTestId('status-msg').innerText()).includes('Цена или Сумма?'), 'вопрос ИИ на экране');
    expect(await headers()).toBe(START);
    await say('которое побольше');
    await headersBe(FIRST);
    expect(mock.chats.at(-1)!.body).toContain('Цена или Сумма?');
    await undo();
  });

  it('отозванный ключ: новое окно ключа и повтор той же команды', async () => {
    mock.reset();
    mock.replies.push({ status: 401, body: { error: { code: 401, message: 'User not found.' } } }, toolReply([['moveColumns', { columns: ['Сумма'], target: 'start' }]]));
    await say('деньги покажи раньше остального');
    const dlg = page.getByTestId('ai-connect');
    await dlg.waitFor();
    expect(await dlg.getByTestId('ok').isDisabled()).toBe(true); // старый ключ не предлагается
    await dlg.getByTestId('connect-key').fill('sk-or-v1-e2e-words-2');
    await dlg.getByTestId('ok').click();
    await headersBe(FIRST);
    expect(mock.chats.at(-1)!.headers.authorization).toBe('Bearer sk-or-v1-e2e-words-2');
    await undo();
  });

  it('в окне не было ошибок', () => expect(errors).toEqual([]));
});
