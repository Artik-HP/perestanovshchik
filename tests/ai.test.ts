// ИИ для команд: клиент OpenRouter, цикл «модель → проверка → исправление», выполнение одним
// действием. Реальная сеть не используется: OpenRouter подменён локальным сервером.
import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest';
import { buildBody, MAX_RETRIES, withActiveSheet } from '../src/ai/agent';
import { aiCommand } from '../src/ai/command';
import { AiError, OpenRouterClient } from '../src/ai/openrouter';
import { CoreService } from '../src/service/service';
import type { CommandResult, DocInfo } from '../src/service/types';
import { MockOpenRouter, textReply, toolReply } from './mock-openrouter';

const dir = mkdtempSync(join(tmpdir(), 'perest-ai-'));
const PROMPT = readFileSync('resources/ai/system-prompt.md', 'utf-8');
const KEY = 'sk-or-v1-test-0000';
let n = 0;
const mock = new MockOpenRouter();
let url = '';
let svc: CoreService;

beforeAll(async () => {
  url = await mock.start();
});
afterAll(() => mock.stop());
beforeEach(() => {
  mock.reset();
  svc = new CoreService(join(dir, `bak${++n}`), join(dir, `r${n}.json`));
});

async function open(rows: unknown[][], sheets: Record<string, unknown[][]> = {}): Promise<DocInfo> {
  const b = new ExcelJS.Workbook();
  b.addWorksheet('Склад').addRows(rows);
  for (const [name, r] of Object.entries(sheets)) b.addWorksheet(name).addRows(r);
  const path = join(dir, `ф${++n}.xlsx`);
  await b.xlsx.writeFile(path);
  return svc.open(path);
}

const cells = (d: DocInfo, i = 0) => {
  const wb = (svc as unknown as { docs: Map<string, { wb: import('../src/core/workbook').Workbook }> }).docs.get(d.docId)!.wb;
  return wb.hf.getSheetSerialized(wb.order[i]).map((r) => r.map((v) => (v === '' || v === undefined ? null : v)));
};

function client(o: Partial<ConstructorParameters<typeof OpenRouterClient>[0]> = {}) {
  return new OpenRouterClient({ baseUrl: url, apiKey: KEY, appUrl: 'app://perestanovshchik', appTitle: 'Perestanovshchik tablits', sleep: async () => {}, ...o });
}

function run(d: DocInfo, text: string, o: { strong?: boolean; recent?: string[]; dialog?: { text: string; reply: string }; onPlan?(calls: unknown[]): void; params?: string[]; samples?: number; plan?: boolean; sheet?: number; signal?: AbortSignal; c?: OpenRouterClient } = {}): Promise<CommandResult> {
  const c = o.c ?? client();
  return aiCommand(
    {
      core: svc,
      chat: (b, s) => c.chat(b, s),
      model: 'mock/model',
      modelParams: o.params ?? [],
      sampleRows: o.samples ?? 0,
      maxTokens: 4000,
      systemPrompt: PROMPT,
      signal: o.signal,
      strong: o.strong ? { model: 'mock/strong', modelParams: [] } : undefined,
      recent: o.recent,
      dialog: o.dialog,
      onPlan: o.onPlan,
    },
    { docId: d.docId, sheet: o.sheet ?? d.sheets[0].id, text, plan: o.plan },
  );
}

const HEAD = ['Товар', 'Цена', 'Количество', 'Сумма'];
const ROWS = [HEAD, ['чай', 10, 2, 20], ['кофе', 30, 1, 30]];

describe('Критерий 13: команда ИИ выполняется сразу, отчёт, одна отмена', () => {
  it('«поставь Цену сразу после Количества» → вызов операции → применено без вопросов', async () => {
    const d = await open(ROWS);
    mock.replies.push(toolReply([['moveColumns', { columns: ['Цена'], target: { after: 'Количество' } }]], 0.00042));
    const r = await run(d, 'поставь Цену сразу после Количества');
    if (!r.ok) throw new Error(JSON.stringify(r));
    expect(r.by).toBe('ai');
    expect(r.ai).toEqual({ model: 'mock/model', cost: 0.00042 });
    expect(r.report.steps).toEqual(['Столбец «Цена» перемещён после «Количество»']);
    expect(cells(d)[0]).toEqual(['Товар', 'Количество', 'Цена', 'Сумма']);
    expect((await svc.history(d.docId)).items).toHaveLength(1);
    await svc.undo(d.docId);
    expect(cells(d)).toEqual(ROWS);

    // Что ушло в OpenRouter: tools — весь каталог, temperature 0, заголовки программы и ключ.
    const req = mock.chats[0];
    expect(mock.chats).toHaveLength(1);
    const tools = (req.json!.tools as { function: { name: string } }[]).map((x) => x.function.name);
    expect(tools).toContain('moveColumns');
    expect(tools).not.toContain('pasteClip'); // внутренние операции ИИ не видит
    expect(req.json).toMatchObject({ model: 'mock/model', temperature: 0, max_tokens: 4000, tool_choice: 'auto' });
    expect(req.headers['http-referer']).toBe('app://perestanovshchik');
    expect(req.headers['x-openrouter-title']).toBe('Perestanovshchik tablits');
    expect(req.headers.authorization).toBe(`Bearer ${KEY}`);
    const msgs = req.json!.messages as { role: string; content: string }[];
    expect(msgs[0]).toEqual({ role: 'system', content: PROMPT });
    expect(msgs[1].content).toContain('поставь Цену сразу после Количества');
  });

  it('«Показывать план»: шаги без изменений, выполнение — потом', async () => {
    const d = await open(ROWS);
    mock.replies.push(toolReply([['sortRows', { keys: [{ column: 'Цена', descending: true }] }]]));
    const r = await run(d, 'дорогие наверх', { plan: true });
    expect(r).toMatchObject({ ok: false, kind: 'plan', by: 'ai', steps: ['Строки отсортированы по «Цена» (по убыванию)'] });
    expect(cells(d)).toEqual(ROWS);
  });
});

describe('Критерий 14: три шага, третий с несуществующим столбцом', () => {
  const plan: [string, unknown][] = [
    ['moveColumns', { columns: ['Сумма'], target: 'start' }],
    ['sortRows', { keys: [{ column: 'Цена' }] }],
    ['moveColumns', { columns: ['Скидка'], target: 'end' }],
  ];

  it('после двух неудачных исправлений таблица в исходном виде, понятное сообщение', async () => {
    const d = await open(ROWS);
    for (let i = 0; i <= MAX_RETRIES; i++) mock.replies.push(toolReply(plan, 0.001));
    const r = await run(d, 'сделай отчёт');
    expect(r).toMatchObject({ ok: false, kind: 'ai', code: 'failed' });
    expect(r.ok === false && 'message' in r && r.message).toMatch(/после двух исправлений — ничего не изменено.*шаг 3.*«Скидка» не найден/);
    expect(cells(d)).toEqual(ROWS);
    expect((await svc.doc(d.docId)).canUndo).toBe(false);
    expect(mock.chats).toHaveLength(3); // первый запрос + 2 повтора
    // Модели вернули результат проверки по каждому шагу.
    const tools = (mock.chats[1].json!.messages as { role: string; content: string }[]).filter((m) => m.role === 'tool');
    expect(tools.map((m) => m.content)).toEqual([
      expect.stringMatching(/^Проверка пройдена: Столбец «Сумма» перемещён в начало/),
      expect.stringMatching(/^Проверка пройдена: Строки отсортированы по «Цена»/),
      expect.stringMatching(/^Ошибка: Столбец «Скидка» не найден/),
    ]);
    expect(r.ok === false && 'ai' in r && r.ai?.cost).toBeCloseTo(0.003);
  });

  it('резервная модель: выполняет то, с чем основная не справилась, стоимость общая', async () => {
    const d = await open(ROWS);
    for (let i = 0; i <= MAX_RETRIES; i++) mock.replies.push(toolReply(plan, 0.001));
    mock.replies.push(toolReply([['moveColumns', { columns: ['Сумма'], target: 'start' }]], 0.02, 'mock/strong'));
    const r = await run(d, 'сделай отчёт', { strong: true });
    expect(r).toMatchObject({ ok: true, ai: { model: 'mock/strong' } });
    expect(r.ok && r.ai?.cost).toBeCloseTo(0.023);
    expect(mock.chats.map((c) => c.json!.model)).toEqual(['mock/model', 'mock/model', 'mock/model', 'mock/strong']);
    expect(cells(d)[0]).toEqual(['Сумма', 'Товар', 'Цена', 'Количество']);
  });

  it('резервная модель: недоступная основная — да; ключ, деньги и отказ — нет', async () => {
    const d = await open(ROWS);
    mock.replies.push({ status: 404, body: { error: { code: 404, message: 'No endpoints found' } } }, toolReply([['moveColumns', { columns: ['Сумма'], target: 'start' }]]));
    expect(await run(d, 'сделай', { strong: true })).toMatchObject({ ok: true });
    for (const status of [401, 402]) {
      mock.reset();
      mock.replies.push({ status, body: { error: { code: status, message: 'x' } } });
      expect(await run(d, 'сделай', { strong: true })).toMatchObject({ ok: false, kind: 'ai' });
      expect(mock.chats, String(status)).toHaveLength(1);
    }
    mock.reset();
    mock.replies.push(textReply('Удалять данные нельзя.'));
    expect(await run(d, 'удали всё', { strong: true })).toMatchObject({ ok: false, code: 'noAction' });
    expect(mock.chats).toHaveLength(1);
  });

  it('резервная тоже не помогла — сообщение основной, таблица прежняя', async () => {
    const d = await open(ROWS);
    for (let i = 0; i <= MAX_RETRIES; i++) mock.replies.push(toolReply(plan, 0.001));
    mock.replies.push({ status: 402, body: { error: { code: 402, message: 'x' } } });
    expect(await run(d, 'сделай отчёт', { strong: true })).toMatchObject({ ok: false, kind: 'ai', code: 'failed' });
    expect(cells(d)).toEqual(ROWS);
  });

  it('прошлые команды уходят в запрос — «то же самое с Суммой» понятно', async () => {
    const d = await open(ROWS);
    mock.replies.push(toolReply([['moveColumns', { columns: ['Сумма'], target: 'start' }]]));
    await run(d, 'то же самое с суммой', { recent: ['цену подальше'] });
    expect(JSON.stringify(mock.chats[0].json!.messages)).toContain('цену подальше');
  });

  it('вопрос модели и ответ пользователя — один разговор', async () => {
    const d = await open([['Товар', 'Цена закупки', 'Цена продажи'], ['чай', 10, 20]]);
    mock.replies.push(textReply('Какую цену: закупки или продажи?'));
    const q = await run(d, 'цену вперёд');
    expect(q).toMatchObject({ ok: false, code: 'noAction', reply: 'Какую цену: закупки или продажи?' });
    expect(!q.ok && q.kind === 'ai' && q.message).toContain('Ответьте в строке команд');
    mock.replies.push(toolReply([['moveColumns', { columns: ['Цена продажи'], target: 'start' }]]));
    expect(await run(d, 'продажи', { dialog: { text: 'цену вперёд', reply: 'Какую цену: закупки или продажи?' } })).toMatchObject({ ok: true });
    const messages = mock.chats[1].json!.messages as { role: string; content: string }[];
    expect(messages.map((m) => m.role)).toEqual(['system', 'user', 'assistant', 'user']);
    expect(messages[1].content).toBe('цену вперёд');
    expect(messages[3].content).toContain('продажи');
    expect(cells(d)[0]).toEqual(['Цена продажи', 'Товар', 'Цена закупки']);
  });

  it('«отгруженные» находит «Отгружен» в таблице, а само значение в интернет не уходит', async () => {
    const d = await open([['Товар', 'Статус'], ['чай', 'Отгружен'], ['кофе', 'в пути'], ['соль', 'Отгружен']]);
    mock.replies.push(toolReply([['moveRowsByCondition', { conditions: [{ column: 'Статус', op: 'eq', value: 'отгружённые' }], to: { sheet: 'Готово' } }]]));
    const plans: unknown[][] = [];
    expect(await run(d, 'всё, что отгружено, отдельно', { onPlan: (c) => plans.push(c) })).toMatchObject({ ok: true });
    expect(cells(d)).toEqual([['Товар', 'Статус'], ['кофе', 'в пути']]);
    expect(cells(d, 1)).toEqual([['Товар', 'Статус'], ['чай', 'Отгружен'], ['соль', 'Отгружен']]);
    // В памяти для следующих команд — слова модели, а не значение ячейки.
    expect(JSON.stringify(plans)).toContain('отгружённые');
    expect(JSON.stringify(plans)).not.toContain('"Отгружен"');
    expect(JSON.stringify(mock.chats)).not.toContain('Отгружен"');
  });

  it('план показывает настоящее значение; похожих значений несколько — условие не меняется', async () => {
    const d = await open([['Товар', 'Статус'], ['чай', 'Отгружен'], ['кофе', 'Отгружена']]);
    const call: [string, unknown][] = [['moveRowsByCondition', { conditions: [{ column: 'Статус', op: 'eq', value: 'отгруженные' }], to: 'end' }]];
    mock.replies.push(toolReply(call));
    const p = await run(d, 'отгруженные вниз', { plan: true });
    expect(!p.ok && p.kind === 'plan' && JSON.stringify(p.calls)).toContain('отгруженные');
    const one = await open([['Товар', 'Статус'], ['чай', 'Отгружен'], ['кофе', 'в пути']]);
    mock.replies.push(toolReply(call));
    const r = await run(one, 'отгруженные вниз', { plan: true });
    expect(!r.ok && r.kind === 'plan' && r.steps.join()).toContain('Отгружен');
  });

  it('модель исправилась со второго раза — выполняется исправленный план', async () => {
    const d = await open(ROWS);
    mock.replies.push(toolReply(plan), toolReply(plan.slice(0, 2)));
    const r = await run(d, 'сделай отчёт');
    expect(r.ok).toBe(true);
    expect(cells(d)[0]).toEqual(['Сумма', 'Товар', 'Цена', 'Количество']);
  });
});

describe('Критерий 15: операции нет в каталоге', () => {
  it('вызов отклоняется, ничего не выполняется', async () => {
    const d = await open(ROWS);
    for (let i = 0; i <= MAX_RETRIES; i++) mock.replies.push(toolReply([['moveColumns', { columns: ['Цена'], target: 'end' }], ['deleteRows', { rows: [2] }]]));
    const r = await run(d, 'удали чай');
    expect(r.ok === false && 'message' in r && r.message).toMatch(/Операции «deleteRows» нет в каталоге/);
    expect(cells(d)).toEqual(ROWS);
  });

  it('внутренняя операция (перенос между файлами) ИИ тоже недоступна', async () => {
    const d = await open(ROWS);
    for (let i = 0; i <= MAX_RETRIES; i++) mock.replies.push(toolReply([['cutBlock', { sheet: 'Склад', kind: 'rows', rows: [1] }]]));
    const r = await run(d, 'вырежи');
    expect(r.ok === false && 'message' in r && r.message).toMatch(/«cutBlock» нет в каталоге/);
    expect(cells(d)).toEqual(ROWS);
  });

  it('аргументы — не JSON: ошибка возвращается модели', async () => {
    const d = await open(ROWS);
    const bad = toolReply([['moveColumns', {}]]);
    (bad.body as { choices: { message: { tool_calls: { function: { arguments: string } }[] } }[] }).choices[0].message.tool_calls[0].function.arguments = '{oops';
    mock.replies.push(bad, toolReply([['moveColumns', { columns: ['Цена'], target: 'end' }]]));
    const r = await run(d, 'Цену в конец, пожалуйста');
    expect(r.ok).toBe(true);
    const tool = (mock.chats[1].json!.messages as { role: string; content: string }[]).find((m) => m.role === 'tool');
    expect(tool?.content).toMatch(/некорректный JSON/);
  });
});

describe('Критерий 16: план затирает непустые ячейки', () => {
  it('без подтверждения, точное число затёртых, Ctrl+Z восстанавливает', async () => {
    const d = await open(ROWS);
    mock.replies.push(toolReply([['moveRange', { from: 'A2:B3', to: 'C2', mode: 'replace' }]]));
    const r = await run(d, 'перенеси товары и цены поверх количества');
    if (!r.ok) throw new Error(JSON.stringify(r));
    expect(r.report.overwritten).toBe(4);
    expect(r.report.notes).toContain('Затёрто непустых ячеек: 4. Вернуть — Ctrl+Z');
    await svc.undo(d.docId);
    expect(cells(d)).toEqual(ROWS);
  });
});

describe('Критерий 17: что уходит в OpenRouter', () => {
  const SECRET = [HEAD, ['секрет-чай-7781', 98765.4321, 2, 'конфиденциально'], ['кофе-тайна', 12345.678, 1, 'тайна']];

  it('«Отправлять примеры строк: Нет» — в теле запроса нет значений ячеек, кроме заголовков', async () => {
    const d = await open(SECRET, { Архив: [['Дата'], ['архив-секрет-55']] });
    mock.replies.push(toolReply([['moveColumns', { columns: ['Цена'], target: 'end' }]]));
    await run(d, 'Цену в конец');
    const body = mock.chats[0].body;
    for (const h of [...HEAD, 'Дата', 'Склад', 'Архив']) expect(body).toContain(h);
    for (const v of ['секрет-чай-7781', '98765', '12345', 'конфиденциально', 'тайна', 'кофе', 'архив-секрет-55']) expect(body).not.toContain(v);
  });

  it('«5 строк» — примеры уходят, только с текущего листа', async () => {
    const d = await open(SECRET, { Архив: [['Дата'], ['архив-секрет-55']] });
    mock.replies.push(toolReply([['moveColumns', { columns: ['Цена'], target: 'end' }]]));
    await run(d, 'Цену в конец', { samples: 5 });
    const body = mock.chats[0].body;
    expect(body).toContain('секрет-чай-7781');
    expect(body).toContain('98765.4321');
    expect(body).not.toContain('архив-секрет-55');
  });

  it('структура: размеры, буквы, типы столбцов, выделение, объединения', async () => {
    const d = await open(ROWS);
    const ctx = await svc.aiContext(d.docId, d.sheets[0].id, { r1: 1, c1: 0, r2: 1048575, c2: 1 }, 0);
    expect(ctx.activeSheet).toBe('Склад');
    expect(ctx.selection).toBe('A2:B3');
    expect(ctx.sheets[0]).toMatchObject({ name: 'Склад', rows: 3, cols: 4, hasHeader: true });
    expect(ctx.sheets[0].columns).toEqual([
      { letter: 'A', header: 'Товар', type: 'text' },
      { letter: 'B', header: 'Цена', type: 'number' },
      { letter: 'C', header: 'Количество', type: 'number' },
      { letter: 'D', header: 'Сумма', type: 'number' },
    ]);
  });
});

describe('Критерий 19 и ошибки OpenRouter — понятными сообщениями', () => {
  const err = async (setup: () => void, c = client()) => {
    const d = await open(ROWS);
    setup();
    const r = await run(d, 'что-нибудь', { c });
    expect(cells(d)).toEqual(ROWS);
    if (r.ok || r.kind !== 'ai') throw new Error(JSON.stringify(r));
    return r;
  };

  it('нет интернета → «Нет подключения к интернету»', async () => {
    const r = await err(() => (mock.offline = true));
    expect(r).toMatchObject({ code: 'offline', message: 'Нет подключения к интернету' });
    const closed = await err(() => {}, client({ baseUrl: 'http://127.0.0.1:9/api/v1' }));
    expect(closed.code).toBe('offline');
  });

  it('401, 402, 403, 502, 503 и ошибка внутри ответа 200', async () => {
    const cases: [number, string, unknown?][] = [
      [401, 'badKey'],
      [402, 'noCredits'],
      [403, 'forbidden'],
      [502, 'modelUnavailable'],
      [503, 'noProvider'],
    ];
    for (const [status, code] of cases) {
      const r = await err(() => mock.replies.push({ status, body: { error: { code: status, message: 'x' } } }));
      expect(r.code, String(status)).toBe(code);
    }
    const r = await err(() => mock.replies.push({ body: { error: { code: 502, message: 'provider died' } } }));
    expect(r.code).toBe('modelUnavailable');
    expect(r.message).toMatch(/Модель сейчас недоступна.*provider died/);
  });

  it('429 — повтор с нарастающей паузой, затем успех', async () => {
    const d = await open(ROWS);
    const waits: number[] = [];
    const c = client({ sleep: async (ms) => void waits.push(ms) });
    mock.replies.push({ status: 429, body: { error: { code: 429, message: 'Rate limit exceeded' } } }, { status: 429, body: {} }, toolReply([['moveColumns', { columns: ['Цена'], target: 'end' }]]));
    const r = await run(d, 'Цену в конец', { c });
    expect(r.ok).toBe(true);
    expect(waits).toEqual([2000, 4000]);
  });

  it('429 подряд больше трёх раз — «Слишком много запросов»', async () => {
    const r = await err(() => {
      for (let i = 0; i < 4; i++) mock.replies.push({ status: 429, body: {} });
    });
    expect(r.code).toBe('rateLimit');
  });

  it('таймаут и «Остановить»', async () => {
    const t1 = await err(() => mock.replies.push({ ...toolReply([]), delay: 500 }), client({ timeoutMs: 100 }));
    expect(t1.code).toBe('timeout');

    const d = await open(ROWS);
    mock.replies.push({ ...toolReply([['moveColumns', { columns: ['Цена'], target: 'end' }]]), delay: 400 });
    const ctl = new AbortController();
    setTimeout(() => ctl.abort(), 50);
    const r = await run(d, 'Цену в конец', { signal: ctl.signal });
    expect(r).toMatchObject({ ok: false, kind: 'ai', code: 'cancelled', message: 'Команда остановлена — ничего не изменено' });
    expect(cells(d)).toEqual(ROWS);
  });

  it('модель ответила текстом без действий', async () => {
    const r = await err(() => mock.replies.push(textReply('Удалять строки я не могу — таких операций нет.')));
    expect(r.code).toBe('noAction');
    expect(r.message).toMatch(/Удалять строки я не могу/);
  });
});

describe('Уточняющий вопрос, текущий лист, режим JSON, тело запроса', () => {
  it('два столбца «Цена» — вопрос с вариантами, ничего не применено', async () => {
    const d = await open([['Товар', 'Цена', 'Склад', 'Цена'], ['чай', 1, 'А', 2]]);
    mock.replies.push(toolReply([['moveColumns', { columns: ['Цена'], target: 'start' }]]));
    const r = await run(d, 'цену вперёд');
    expect(r).toMatchObject({ ok: false, kind: 'error', error: { code: 'ambiguousColumn' } });
    expect(r.ok === false && 'error' in r && r.error.options!.map((o) => o.value)).toEqual(['B', 'D']);
    expect(mock.chats).toHaveLength(1); // модель не переспрашиваем — спрашиваем пользователя
  });

  it('операции без листа выполняются на ТЕКУЩЕМ листе, а не на первом', async () => {
    const d = await open(ROWS, { Второй: [['Б', 'А'], [2, 1]] });
    mock.replies.push(toolReply([['reorderColumns', { preset: 'alphabetical' }]]));
    const r = await run(d, 'по алфавиту', { sheet: d.sheets[1].id });
    expect(r.ok).toBe(true);
    expect(cells(d, 1)[0]).toEqual(['А', 'Б']);
    expect(cells(d, 0)).toEqual(ROWS);
    expect(withActiveSheet([{ op: 'transpose', params: { range: 'A1:B2' } }], await svc.aiTools(), 'Лист 2')).toEqual([
      { op: 'transpose', params: { range: "'Лист 2'!A1:B2" } },
    ]);
  });

  it('модель без tools — ответ по JSON-схеме', async () => {
    const d = await open(ROWS);
    mock.replies.push(textReply(JSON.stringify({ calls: [{ op: 'moveColumns', params: { columns: ['Цена'], target: 'end' } }] })));
    const r = await run(d, 'Цену в конец', { params: ['response_format', 'temperature'] });
    expect(r.ok).toBe(true);
    const body = mock.chats[0].json!;
    expect(body.tools).toBeUndefined();
    expect(body.response_format).toMatchObject({ type: 'json_schema', json_schema: { name: 'plan' } });
    expect(body.provider).toEqual({ require_parameters: true });
  });

  it('разбирает сериализованные параметры, а имена листов и столбцов оставляет обычным текстом', async () => {
    const tools = await svc.aiTools();
    expect(withActiveSheet([
      { op: 'moveColumns', params: { columns: '["Кол-во"]', target: '{"after":"Клиент"}' } },
      { op: 'moveRowsByCondition', params: { conditions: ['{"column":"Статус","op":"eq","value":"[]"}'], to: '{"sheet":"Архив"}' } },
      { op: 'transferByKey', params: { from: 'Склад' } },
      { op: 'moveValuesBetweenColumns', params: { from: 'Цена', to: 'Стоимость' } },
    ], tools, 'Заказы')).toEqual([
      { op: 'moveColumns', params: { columns: ['Кол-во'], target: { after: 'Клиент' }, sheet: 'Заказы' } },
      { op: 'moveRowsByCondition', params: { conditions: [{ column: 'Статус', op: 'eq', value: '[]' }], to: { sheet: 'Архив' }, sheet: 'Заказы' } },
      { op: 'transferByKey', params: { from: 'Склад', sheet: 'Заказы' } },
      { op: 'moveValuesBetweenColumns', params: { from: 'Цена', to: 'Стоимость', sheet: 'Заказы' } },
    ]);
  });

  it('отправляются только поддерживаемые моделью параметры', () => {
    const base = { chat: async () => ({}), check: async () => ({ ok: true as const, steps: [] }), model: 'm', systemPrompt: '', tools: [], context: { activeSheet: 'Л', sheets: [] }, text: '', maxTokens: 100 };
    const reasoning = buildBody({ ...base, modelParams: ['tools', 'tool_choice', 'reasoning', 'max_tokens'] }, []);
    expect(reasoning.temperature).toBeUndefined(); // у модели нет temperature — не отправляем
    expect(reasoning.reasoning).toEqual({ effort: 'low', exclude: true });
    expect(reasoning.provider).toEqual({ require_parameters: true });
    const plain = buildBody({ ...base, modelParams: ['tools', 'temperature'] }, []);
    expect(plain).toMatchObject({ temperature: 0, tools: [] });
    expect(plain.tool_choice).toBeUndefined();
    const unknown = buildBody({ ...base, modelParams: [] }, []);
    expect(unknown).toMatchObject({ temperature: 0, tool_choice: 'auto' });
    expect(unknown.provider).toBeUndefined();
  });
});

describe('Список моделей и проверка ключа', () => {
  it('только модели с tools или JSON-схемой; цена за 1 млн токенов; бесплатные помечены', async () => {
    const list = await client().models();
    expect(list.map((m) => m.id)).toEqual(['mock/model', 'mock/free:free', 'mock/json-only', 'openrouter/auto']);
    expect(list[0]).toMatchObject({ promptPrice: 0.1, completionPrice: 0.5, free: false, tools: true, json: true });
    expect(list[1]).toMatchObject({ free: true, tools: true });
    expect(list[2]).toMatchObject({ tools: false, json: true });
    expect(list[3]).toMatchObject({ promptPrice: null, free: false });
  });

  it('«Проверить ключ»', async () => {
    expect(await client().keyInfo()).toEqual({ label: 'тест', usage: 0.0123, limit: 3, limitRemaining: 2.9877, isFreeTier: false });
    await expect(client({ apiKey: 'bad' }).keyInfo()).rejects.toThrow(AiError);
    await expect(client({ apiKey: undefined }).chat({})).rejects.toMatchObject({ code: 'noKey' });
  });
});
