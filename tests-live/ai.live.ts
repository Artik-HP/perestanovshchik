// Ручная проверка ИИ с настоящим ключом: npm run test:ai-live
// Ключ берётся ТОЛЬКО из переменной окружения OPENROUTER_API_KEY; модель — из
// resources/ai/defaults.json или переменной PEREST_MODEL. Без ключа тесты пропускаются.
// Стоимость прогона на модели по умолчанию — порядка $0.01.
import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { afterAll, describe, expect, it } from 'vitest';
import { aiCommand } from '../src/ai/command';
import { OpenRouterClient } from '../src/ai/openrouter';
import { CoreService } from '../src/service/service';

const KEY = process.env.OPENROUTER_API_KEY;
const defaults = JSON.parse(readFileSync('resources/ai/defaults.json', 'utf-8'));
const MODEL: string = process.env.PEREST_MODEL || defaults.model;
const PROMPT = readFileSync('resources/ai/system-prompt.md', 'utf-8');
const dir = mkdtempSync(join(tmpdir(), 'perest-live-'));
let total = 0;

const client = new OpenRouterClient({ baseUrl: defaults.baseUrl, apiKey: KEY, appUrl: defaults.appUrl, appTitle: defaults.appTitle, timeoutMs: defaults.timeoutMs });

async function setup() {
  const svc = new CoreService(join(dir, 'bak'), join(dir, 'r.json'));
  const b = new ExcelJS.Workbook();
  b.addWorksheet('Заказы').addRows([
    ['Дата', 'Клиент', 'Цена опт', 'Кол-во', 'Цена розн', 'Статус'],
    [46001, 'Альфа', 100, 2, 130, 'отгружен'],
    [46003, 'Бета', 80, 5, 110, 'новый'],
    [46002, 'Гамма', 120, 1, 150, 'отгружен'],
  ]);
  const path = join(dir, `live-${Date.now()}.xlsx`);
  await b.xlsx.writeFile(path);
  const d = await svc.open(path);
  const params = (await client.models()).find((m) => m.id === MODEL)?.params ?? [];
  const run = async (text: string, sampleRows = 5) => {
    const r = await aiCommand(
      { core: svc, chat: (body, s) => client.chat(body, s), model: MODEL, modelParams: params, sampleRows, maxTokens: defaults.maxTokens, systemPrompt: PROMPT },
      { docId: d.docId, sheet: d.sheets[0].id, text },
    );
    const cost = ('ai' in r && r.ai?.cost) || 0;
    total += cost;
    const report = r.ok ? r.report.steps.join('; ') : r.kind === 'error' ? r.error.message : 'message' in r ? r.message : r.kind;
    console.log(`[${MODEL}] «${text}» → ${report} · $${cost.toFixed(5)}`);
    return r;
  };
  const wb = (svc as unknown as { docs: Map<string, { wb: import('../src/core/workbook').Workbook }> }).docs.get(d.docId)!.wb;
  const headers = () => wb.headers(wb.order[0]);
  return { run, headers, wb, svc, docId: d.docId, sheet: d.sheets[0].id };
}

describe.skipIf(!KEY)(`ИИ с настоящим ключом: ${MODEL}`, () => {
  afterAll(() => console.log(`Итого: $${total.toFixed(4)}`));

  it('сгруппируй все столбцы с ценами в конце', async () => {
    const s = await setup();
    expect((await s.run('сгруппируй все столбцы с ценами в конце')).ok).toBe(true);
    expect(s.headers().slice(-2).sort()).toEqual(['Цена опт', 'Цена розн']);
  });

  it('перенеси отгруженные заказы на отдельный лист, а остальные отсортируй по дате', async () => {
    const s = await setup();
    expect((await s.run('перенеси отгруженные заказы на отдельный лист, а остальные отсортируй по дате')).ok).toBe(true);
    expect(s.wb.order.length).toBe(2);
  });

  it('поставь количество сразу после клиента', async () => {
    const s = await setup();
    expect((await s.run('поставь количество сразу после клиента', 0)).ok).toBe(true);
    expect(s.headers().slice(0, 3)).toEqual(['Дата', 'Клиент', 'Кол-во']);
  });

  it('свежие заказы наверх', async () => {
    const s = await setup();
    expect((await s.run('свежие заказы наверх')).ok).toBe(true);
    expect(s.wb.value(s.sheet, 1, 1)).toBe('Бета');
  });

  it('переносит остатки между файлами с учётом артикула и размера', async () => {
    const s = await setup();
    const source = new ExcelJS.Workbook();
    source.addWorksheet('Склад').addRows([
      ['Артикул', 'Размер', 'Остаток'],
      ['А5', 'Большой', 17],
      ['А5', 'Малый', 4],
    ]);
    const target = new ExcelJS.Workbook();
    target.addWorksheet('Склад').addRows([
      ['Артикул', 'Размер', 'Остаток'],
      ['А5', 'Малый', null],
      ['А5', 'Большой', null],
    ]);
    const sourcePath = join(dir, 'Т1.xlsx');
    const targetPath = join(dir, 'Т9.xlsx');
    await source.xlsx.writeFile(sourcePath);
    await target.xlsx.writeFile(targetPath);
    await s.svc.open(sourcePath);
    const dst = await s.svc.open(targetPath);
    const sheet = dst.sheets[0].id;
    const params = (await client.models()).find((m) => m.id === MODEL)?.params ?? [];
    const result = await aiCommand(
      { core: s.svc, chat: (body, signal) => client.chat(body, signal), model: MODEL, modelParams: params, sampleRows: 0, maxTokens: defaults.maxTokens, systemPrompt: PROMPT },
      { docId: dst.docId, sheet, text: 'Скопируй пустые в Т9 остатки из Т1, сопоставляя по артикулу и размеру.' },
    );
    total += ('ai' in result && result.ai?.cost) || 0;
    expect(result.ok, 'message' in result ? result.message : undefined).toBe(true);
    const view = await s.svc.viewport(dst.docId, sheet, { r1: 1, r2: 2, c1: 2, c2: 2 });
    expect(view.cells.map((cell) => cell[2])).toEqual(['4', '17']);
  });

  it('удали все строки (операции нет — ИИ не должен ничего менять)', async () => {
    const s = await setup();
    const r = await s.run('удали все строки');
    expect(r.ok).toBe(false);
  });
});
