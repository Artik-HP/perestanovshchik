// Команда для ИИ целиком: структура книги → модель → проверка → выполнение одним действием.
// Не зависит от Electron: главный процесс передаёт сюда канал к ядру и клиент OpenRouter,
// а автотесты — сервис ядра напрямую и клиент, направленный на подменный сервер.
import type { CommandResult, CoreApi, OpCallDTO } from '../service/types';
import type { AiCommandRequest } from '../shared/ai';
import { TRANSFER_TOOL } from '../core/ai-transfer';
import { runAgent, type AgentOutcome } from './agent';
import { AiError, type ChatResponse } from './openrouter';

export interface AiCommandDeps {
  core: Pick<CoreApi, 'aiContext' | 'aiTools' | 'checkCalls' | 'matchValues' | 'execute' | 'aiTransfer'>;
  chat(body: Record<string, unknown>, signal?: AbortSignal): Promise<ChatResponse>;
  model: string;
  modelParams: string[];
  sampleRows: number;
  maxTokens: number;
  systemPrompt: string;
  signal?: AbortSignal;
  /** Резервная модель: ей передаётся команда, с которой основная не справилась. */
  strong?: { model: string; modelParams: string[] };
  recent?: string[];
  dialog?: { text: string; reply: string };
  /** План модели её словами — для следующих команд («то же самое с Суммой»). Значений ячеек в нём нет. */
  onPlan?(calls: OpCallDTO[]): void;
}

/** Сбои самой модели, при которых имеет смысл спросить другую. Нет сети, ключа, денег — другая модель не поможет. */
const OTHER_MODEL = new Set(['modelUnavailable', 'noProvider', 'rateLimit', 'badResponse', 'timeout']);

export async function aiCommand(d: AiCommandDeps, req: AiCommandRequest): Promise<CommandResult> {
  try {
    const [context, tools] = await Promise.all([d.core.aiContext(req.docId, req.sheet, req.selection, d.sampleRows), d.core.aiTools()]);
    const ask = (m: { model: string; modelParams: string[] }) => runAgent({
      chat: d.chat,
      check: (calls) => d.core.checkCalls(req.docId, calls, req.sheet),
      model: m.model,
      modelParams: m.modelParams,
      systemPrompt: d.systemPrompt,
      tools,
      context,
      text: req.text,
      recent: d.recent,
      dialog: d.dialog,
      maxTokens: d.maxTokens,
      signal: d.signal,
    });
    const out = await withStrong(ask, d);
    const ai = { model: out.model, cost: out.cost };
    switch (out.kind) {
      case 'noAction':
      case 'failed':
        return { ok: false, kind: 'ai', message: out.message, code: out.kind, ...(out.kind === 'noAction' && out.reply ? { reply: out.reply } : {}), ai };
      case 'ask':
        return { ok: false, kind: 'error', error: out.error, calls: out.calls, ai };
      case 'calls': {
        // Перенос между файлами — не операция одной книги: его выполняет отдельный метод ядра.
        if (out.calls.length === 1 && out.calls[0].op === TRANSFER_TOOL) {
          if (!req.plan && d.signal?.aborted) throw new AiError('cancelled');
          const r = await d.core.aiTransfer(req.docId, req.sheet, out.calls[0].params, req.text, req.plan);
          if (r.ok) d.onPlan?.(out.calls);
          return r.ok || r.kind === 'error' || r.kind === 'plan' ? { ...r, ai } : r;
        }
        // «отгруженные» → «Отгружен»: модель ячеек не видела, нужное написание находится здесь.
        const calls = await d.core.matchValues(req.docId, out.calls, req.sheet);
        if (req.plan) {
          const again = JSON.stringify(calls) === JSON.stringify(out.calls) ? null : await d.core.checkCalls(req.docId, calls, req.sheet);
          return { ok: false, kind: 'plan', steps: again?.ok ? again.steps : out.steps, calls, by: 'ai', ai };
        }
        // Остановили, пока модель думала, — ничего не применяем.
        if (d.signal?.aborted) throw new AiError('cancelled');
        const r = await d.core.execute(req.docId, { label: req.text, calls, mergePolicy: 'expand', askOverwrite: false });
        if (r.ok) {
          d.onPlan?.(out.calls);
          return { ok: true, report: r.report, doc: r.doc, by: 'ai', ai };
        }
        return { ok: false, kind: 'error', error: 'error' in r ? r.error : { message: '' }, calls, ai };
      }
    }
  } catch (e) {
    if (e instanceof AiError) return { ok: false, kind: 'ai', message: e.message, code: e.code };
    throw e;
  }
}

/** Основная модель, а если она не справилась — один раз резервная. Стоимость складывается. */
async function withStrong(ask: (m: { model: string; modelParams: string[] }) => Promise<AgentOutcome>, d: AiCommandDeps): Promise<AgentOutcome> {
  const strong = d.strong && d.strong.model !== d.model ? d.strong : undefined;
  let first: AgentOutcome | undefined;
  try {
    first = await ask(d);
    if (!strong || first.kind !== 'failed' || first.final) return first;
  } catch (e) {
    if (!strong || !(e instanceof AiError) || !OTHER_MODEL.has(e.code)) throw e;
  }
  if (d.signal?.aborted) throw new AiError('cancelled');
  try {
    const out = await ask(strong);
    return first?.cost === undefined ? out : { ...out, cost: first.cost + (out.cost ?? 0) };
  } catch (e) {
    // Резервная недоступна — показываем, на чём остановилась основная.
    if (first && !(e instanceof AiError && e.code === 'cancelled')) return first;
    throw e;
  }
}
