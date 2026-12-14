// ИИ переносит значения между файлами: инструмент transferBetweenFiles, структура других файлов в запросе
// (без значений), проверка «только одним вызовом», план без изменений, одна отмена на оба файла.
// Сеть не используется: OpenRouter подменён локальным сервером.
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest';
import { aiCommand } from '../src/ai/command';
import { OpenRouterClient } from '../src/ai/openrouter';
import type { Workbook } from '../src/core/workbook';
import { CoreService } from '../src/service/service';
import type { CommandResult, DocInfo } from '../src/service/types';
import { MockOpenRouter, toolReply } from './mock-openrouter';

const dir = mkdtempSync(join(tmpdir(), 'perest-ai-tr-'));
const mock = new MockOpenRouter();
let url = '';
let svc: CoreService;
let n = 0;

beforeAll(async () => {
  url = await mock.start();
});
afterAll(() => mock.stop());
beforeEach(() => {
  mock.reset();
  svc = new CoreService(join(dir, `bak${++n}`), join(dir, `r${n}.json`));
});

const HEAD = ['Артикул', 'Название', 'Приход'];

async function open(name: string, rows: unknown[][]): Promise<DocInfo> {
  const b = new ExcelJS.Workbook();
  b.addWorksheet('Заказ').addRows([HEAD, ...rows]);
  const path = join(dir, name);
  await b.xlsx.writeFile(path);
  return svc.open(path);
}
const wbOf = (d: DocInfo) => (svc as unknown as { docs: Map<string, { wb: Workbook }> }).docs.get(d.docId)!.wb;
/** Столбец «Приход» (третий): значения строк, заголовок первым. */
const income = (d: DocInfo) => {
  const wb = wbOf(d);
  return wb.hf.getSheetValues(wb.order[0]).map((r) => (r[2] === undefined || r[2] === '' ? null : r[2]));
};

function run(d: DocInfo, text: string, plan = false): Promise<CommandResult> {
  const c = new OpenRouterClient({ baseUrl: url, apiKey: 'sk-or-v1-test-0000', appUrl: 'app://x', appTitle: 'x', sleep: async () => {} });
  return aiCommand(
    { core: svc, chat: (b, s) => c.chat(b, s), model: 'mock/model', modelParams: [], sampleRows: 5, maxTokens: 4000, systemPrompt: 'prompt', signal: undefined },
    { docId: d.docId, sheet: d.sheets[0].id, text, plan },
  );
}

async function pair() {
  const t1 = await open('sales-order-t1.xlsx', [['A1', 'Змазка', 5], ['A2', 'Гель', null], ['A3', 'Сукня', 6]]);
  const t9 = await open('sales-order-t9.xlsx', [['A3', 'Сукня', null], ['A1', 'Змазка', 7], ['A2', 'Гель', null]]);
  return { t1, t9 };
}

describe('ИИ: перенос значений между файлами', () => {
  it('при нехватке ответ остаётся локальным, модель не получает артикул и не может снизить количество',async()=>{
    const secret='закрытый-артикул-918';
    const a=await open('Отправитель.xlsx',[[secret,'Чай',2]]);
    const b=await open('Приём.xlsx',[[secret,'Чай',4]]);
    mock.replies.push(toolReply([['transferBetweenFiles',{from:{file:a.name},columns:['Приход'],key:'Артикул',stock:{mode:'fixed',amount:5}}]]));
    const result=await run(b,'передай пять штук');
    expect(result).toMatchObject({kind:'ai',code:'failed'});
    expect(mock.chats).toHaveLength(1);
    expect(income(a)[1]).toBe(2);expect(income(b)[1]).toBe(4);
    expect(result.ok===false && 'message' in result && result.message).toContain('доступно 2');
  });
  it('в запрос уходит структура другого файла, но не его значения; инструмент виден модели', async () => {
    const { t9 } = await pair();
    mock.replies.push(toolReply([['transferBetweenFiles', { from: { file: 'sales-order-t1.xlsx' }, columns: ['Приход'], move: true }]]));
    await run(t9, 'из файла Т1 перенеси сюда приход туда, где пусто');
    const req = mock.chats[0].json!;
    expect((req.tools as { function: { name: string } }[]).map((x) => x.function.name)).toContain('transferBetweenFiles');
    const user = (req.messages as { role: string; content: string }[])[1].content;
    const json = user.split(String.fromCharCode(10)).find((l) => l.startsWith('{'))!;
    const ctx = JSON.parse(json) as { otherFiles: { name: string; sheets: { columns: { header: string }[]; sampleRows?: unknown }[] }[] };
    expect(ctx.otherFiles.map((x) => x.name)).toEqual(['sales-order-t1.xlsx']);
    expect(ctx.otherFiles[0].sheets[0].columns.map((c) => c.header)).toEqual(HEAD); // заголовки — структура
    // Примеры строк включены (sampleRows: 5), но только для текущего листа: в чужом файле значений нет.
    expect(ctx.otherFiles[0].sheets[0].sampleRows).toBeUndefined();
    expect(JSON.stringify(ctx.otherFiles)).not.toContain('Змазка');
  });

  it('выполняется одним действием: значения — в пустые ячейки, источник очищен, Ctrl+Z возвращает оба файла', async () => {
    const { t1, t9 } = await pair();
    const before = [JSON.stringify(income(t1)), JSON.stringify(income(t9))];
    mock.replies.push(toolReply([['transferBetweenFiles', { from: { file: 'sales-order-t1.xlsx' }, columns: ['Приход'], move: true }]]));
    const r = await run(t9, 'из файла Т1 перенеси сюда приход туда, где пусто');
    if (!r.ok) throw new Error(JSON.stringify(r));
    expect(r.by).toBe('ai');
    expect(r.ai).toMatchObject({ model: 'mock/model' });
    expect(r.docs?.map((x) => x.docId)).toEqual([t1.docId]);
    expect(r.report.recipe).toEqual([]);
    expect(income(t9).slice(1)).toEqual([6, 7, null]); // A3 получил 6, занятое не тронуто, A2 пусто в источнике
    expect(income(t1).slice(1)).toEqual([5, null, null]); // перенесённое из Т1 очищено (A3), A1 остался (в Т9 занят)
    await svc.undo(t9.docId);
    expect([JSON.stringify(income(t1)), JSON.stringify(income(t9))]).toEqual(before);
  });

  it('«Показывать план»: шаги с ключом и числом значений, данные не меняются', async () => {
    const { t1, t9 } = await pair();
    const before = [JSON.stringify(income(t1)), JSON.stringify(income(t9))];
    mock.replies.push(toolReply([['transferBetweenFiles', { from: { file: 'Т1' }, move: false }]]));
    const r = await run(t9, 'подтяни из Т1', true);
    if (r.ok || r.kind !== 'plan') throw new Error(JSON.stringify(r));
    expect(r.by).toBe('ai');
    expect(r.calls).toEqual([]);
    expect(r.transfer).toBeDefined();
    expect(r.steps.join(' | ')).toMatch(/«Артикул» там, «Артикул» здесь.*Будет записано значений: [1-9]/);
    expect([JSON.stringify(income(t1)), JSON.stringify(income(t9))]).toEqual(before);
  });

  it('проверяет и исполняет вариант добавления новых строк с фильтром источника', async () => {
    await open('sales-order-t1.xlsx', [['A1', 'Чай', 100], ['N1', 'Кофе', 8], ['N2', 'Какао', 3]]);
    const t9 = await open('sales-order-t9.xlsx', [['A1', 'Чай', 7]]);
    mock.replies.push(toolReply([['transferBetweenFiles', {
      from: { file: 'Т1' }, columns: ['Приход'], onlyMissing: true, key: 'Артикул',
      sourceFilter: { conditions: [{ column: 'Приход', op: 'ge', value: 5 }], join: 'and' },
    }]]));
    const r = await run(t9, 'Включи новые позиции с приходом от пяти');
    expect(r.ok, JSON.stringify(r)).toBe(true);
    expect(income(t9).slice(1)).toEqual([7, 8]);
  });

  it('вместе с другими операциями — ошибка проверки, модель присылает исправленный план из одного вызова', async () => {
    const { t9 } = await pair();
    mock.replies.push(
      toolReply([
        ['transferBetweenFiles', { from: { file: 'sales-order-t1.xlsx' } }],
        ['sortRows', { keys: [{ column: 'Артикул' }] }],
      ]),
    );
    mock.replies.push(toolReply([['transferBetweenFiles', { from: { file: 'sales-order-t1.xlsx' } }]]));
    const r = await run(t9, 'подтяни из Т1 и отсортируй');
    expect(r.ok, JSON.stringify(r)).toBe(true);
    expect(mock.chats).toHaveLength(2);
    const fb = (mock.chats[1].json!.messages as { role: string; content: string }[]).filter((m) => m.role === 'tool').map((m) => m.content);
    expect(fb.join('\n')).toMatch(/одним вызовом/);
  });

  it('файл, которого нет, — понятная ошибка с перечнем открытых; модель исправляет', async () => {
    const { t9 } = await pair();
    mock.replies.push(toolReply([['transferBetweenFiles', { from: { file: 'sales-order-t5.xlsx' } }]]));
    mock.replies.push(toolReply([['transferBetweenFiles', { from: { file: 'sales-order-t1.xlsx' } }]]));
    const r = await run(t9, 'подтяни из Т5');
    expect(r.ok, JSON.stringify(r)).toBe(true);
    const fb = (mock.chats[1].json!.messages as { role: string; content: string }[]).filter((m) => m.role === 'tool')[0].content;
    expect(fb).toMatch(/Файл «sales-order-t5.xlsx» среди открытых не найден.*sales-order-t1\.xlsx/);
  });

  it('один открытый файл — других файлов в структуре нет', async () => {
    const solo = new CoreService(join(dir, `bak-solo${++n}`), join(dir, `rs${n}.json`));
    const b = new ExcelJS.Workbook();
    b.addWorksheet('Заказ').addRows([HEAD, ['A1', 'x', 1]]);
    const path = join(dir, `solo${n}.xlsx`);
    await b.xlsx.writeFile(path);
    const d = await solo.open(path);
    const ctx = await solo.aiContext(d.docId, d.sheets[0].id, undefined, 0);
    expect(ctx.otherFiles).toBeUndefined();
  });
});
