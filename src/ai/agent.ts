// Команда для ИИ: модель получает структуру книги и каталог операций (как инструменты) и
// отвечает вызовами этих операций. Модель НИЧЕГО не выполняет сама: каждый вызов проверяется
// по схеме и по смыслу (пробное выполнение в транзакции с откатом). При ошибке текст ошибки
// возвращается модели — не больше двух повторных попыток. Применяет план вызывающий код,
// одним действием, только если проверка прошла целиком.
import { quoteSheet } from '../core/address';
import { t } from '../core/i18n';
import type { AiBookContext, CheckResult, ErrorDTO, OpCallDTO, ToolDefinition } from '../service/types';
import { AiError, type ChatMessage, type ChatResponse, type ToolCall } from './openrouter';

/** Сколько раз модель может исправить план после ошибки проверки. */
export const MAX_RETRIES = 2;

/** Ошибки, на которые нужен уточняющий вопрос пользователю, а не исправление моделью. */
const ASK_CODES = new Set(['ambiguousColumn', 'columnNotFoundSimilar']);

export interface AgentDeps {
  chat(body: Record<string, unknown>, signal?: AbortSignal): Promise<ChatResponse>;
  check(calls: OpCallDTO[]): Promise<CheckResult>;
  model: string;
  /** supported_parameters модели; [] — неизвестны (ID введён вручную). */
  modelParams: string[];
  systemPrompt: string;
  tools: ToolDefinition[];
  context: AiBookContext;
  /** Команда пользователя. */
  text: string;
  /** Прошлые команды ИИ в этом файле — чтобы понять «то же самое с Датой». */
  recent?: string[];
  /** Прошлая команда и вопрос, который на неё задала модель: text — ответ пользователя. */
  dialog?: { text: string; reply: string };
  maxTokens: number;
  signal?: AbortSignal;
}

interface Usage {
  /** Модель, которая фактически ответила (OpenRouter может назвать точную версию). */
  model: string;
  /** Стоимость всех запросов команды, $ (если OpenRouter её вернул). */
  cost?: number;
  requests: number;
}

export type AgentOutcome =
  | ({ kind: 'calls'; calls: OpCallDTO[]; steps: string[] } & Usage)
  | ({ kind: 'ask'; calls: OpCallDTO[]; error: ErrorDTO } & Usage)
  /** final — ограничение программы (остаток, ручной выбор): другой модели команду не передаём. */
  | ({ kind: 'failed'; message: string; final?: boolean } & Usage)
  | ({ kind: 'noAction'; message: string; reply?: string } & Usage);

type Mode = 'tools' | 'json';

function modeOf(params: string[]): Mode {
  if (params.length === 0 || params.includes('tools')) return 'tools';
  return 'json';
}

/** Схема ответа для моделей без tools: { calls: [{ op, params }] }. */
function jsonFormat(tools: ToolDefinition[]) {
  return {
    type: 'json_schema',
    json_schema: {
      name: 'plan',
      strict: false,
      schema: {
        type: 'object',
        properties: {
          calls: {
            type: 'array',
            items: {
              type: 'object',
              properties: { op: { type: 'string', enum: tools.map((x) => x.function.name) }, params: { type: 'object' } },
              required: ['op', 'params'],
            },
          },
        },
        required: ['calls'],
      },
    },
  };
}

export function buildBody(d: AgentDeps, messages: ChatMessage[]): Record<string, unknown> {
  const p = d.modelParams;
  const known = p.length > 0;
  const body: Record<string, unknown> = { model: d.model, messages, max_tokens: d.maxTokens };
  // Отправляем только то, что модель поддерживает: с require_parameters лишний параметр
  // отсёк бы всех провайдеров. Temperature = 0 — где она есть.
  if (!known || p.includes('temperature')) body.temperature = 0;
  if (modeOf(p) === 'tools') {
    body.tools = d.tools;
    if (!known || p.includes('tool_choice')) body.tool_choice = 'auto';
  } else body.response_format = jsonFormat(d.tools);
  if (p.includes('reasoning')) body.reasoning = { effort: 'low', exclude: true };
  if (known) body.provider = { require_parameters: true };
  return body;
}

export function userMessage(context: AiBookContext, text: string): string {
  return t('ai.prompt.user', { context: JSON.stringify(context), text });
}

interface Parsed {
  calls: OpCallDTO[];
  /** Ошибка разбора конкретного вызова (номер → текст). */
  errors: Map<number, string>;
  toolCalls: ToolCall[];
  text: string;
}

/**
 * Лист по умолчанию — ТЕКУЩИЙ лист пользователя (операции без листа взяли бы первый):
 * подставляем его в параметр sheet и в адреса диапазонов без имени листа.
 */
export function withActiveSheet(calls: OpCallDTO[], tools: ToolDefinition[], active: string): OpCallDTO[] {
  const props = new Map(tools.map((x) => [x.function.name, x.function.parameters.properties as Record<string, ParameterSchema> | undefined]));
  return calls.map((c) => {
    const fields = props.get(c.op);
    if (!fields || !c.params || typeof c.params !== 'object' || Array.isArray(c.params)) return c;
    const p = { ...(c.params as Record<string, unknown>) };
    for (const [key, field] of Object.entries(fields)) {
      p[key] = decodeContainer(p[key], field);
      if (p[key] === undefined) delete p[key];
    }
    if (fields.sheet && c.op !== 'moveSheet' && (p.sheet === undefined || p.sheet === '')) p.sheet = active;
    // Только адреса исходных диапазонов. У других операций from — имя листа или столбца.
    for (const key of RANGE_SOURCES[c.op] ?? []) {
      const value = p[key];
      if (typeof value === 'string' && !value.includes('!')) p[key] = `${quoteSheet(active)}!${value}`;
    }
    return { op: c.op, params: p };
  });
}

interface ParameterSchema {
  type?: string;
  anyOf?: ParameterSchema[];
  oneOf?: ParameterSchema[];
  properties?: Record<string, ParameterSchema>;
  items?: ParameterSchema;
}

const RANGE_SOURCES: Record<string, string[]> = {
  moveRange: ['from'], copyRange: ['from'], swapRanges: ['a', 'b'], transpose: ['range'],
};

function branches(schema: ParameterSchema): ParameterSchema[] {
  return schema.anyOf ?? schema.oneOf ?? [schema];
}

// Некоторые провайдеры кодируют параметры-объекты и массивы строкой внутри arguments.
// Восстанавливаем только ожидаемый контейнер. Далее всё равно проверяется полная схема операции.
function decodeContainer(value: unknown, schema: ParameterSchema): unknown {
  const variants = branches(schema);
  if (typeof value === 'string') {
    const first = value.trimStart()[0];
    const type = first === '{' ? 'object' : first === '[' ? 'array' : undefined;
    if (!type || !variants.some((v) => v.type === type)) return value;
    try {
      value = JSON.parse(value);
    } catch {
      return value;
    }
  }
  if (Array.isArray(value)) {
    const items = variants.find((v) => v.type === 'array')?.items;
    return items ? value.map((item) => decodeContainer(item, items)) : value;
  }
  if (!value || typeof value !== 'object') return value;
  const fields = new Map(variants.flatMap((v) => Object.entries(v.properties ?? {})));
  return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, fields.has(key) ? decodeContainer(item, fields.get(key)!) : item]));
}

function parseResponse(r: ChatResponse, mode: Mode, toolNames: Set<string>): Parsed {
  const msg = r.choices?.[0]?.message ?? {};
  const text = (msg.content ?? '').trim();
  const calls: OpCallDTO[] = [];
  const errors = new Map<number, string>();
  let raw: { op: string; params: unknown }[] = [];
  const toolCalls = mode === 'tools' ? (msg.tool_calls ?? []) : [];
  if (mode === 'tools') {
    raw = toolCalls.map((tc, i) => {
      try {
        return { op: tc.function?.name ?? '', params: JSON.parse(tc.function?.arguments || '{}') };
      } catch {
        errors.set(i, t('ai.tool.badJson'));
        return { op: tc.function?.name ?? '', params: {} };
      }
    });
  } else if (text) {
    try {
      const j = JSON.parse(text.replace(/^```(?:json)?\s*|\s*```$/g, '')) as { calls?: unknown };
      if (Array.isArray(j.calls)) raw = j.calls as { op: string; params: unknown }[];
    } catch {
      errors.set(0, t('ai.tool.badJson'));
    }
  }
  raw.forEach((c, i) => {
    // Операции вне каталога (в том числе внутренние) отклоняются до любой проверки.
    if (!toolNames.has(c?.op) && !errors.has(i)) errors.set(i, t('err.unknownOperation', { name: String(c?.op ?? '') }));
    calls.push({ op: String(c?.op ?? ''), params: c?.params ?? {} });
  });
  return { calls, errors, toolCalls, text };
}

/** Ответ модели о результате проверки: по шагу — «ок», «ошибка» или «не проверялся». */
function feedback(n: number, failed: number, error: string, steps: string[]): string[] {
  return Array.from({ length: n }, (_, i) =>
    i < failed ? t('ai.tool.ok', { step: steps[i] ?? '' }) : i === failed ? t('ai.tool.error', { error }) : t('ai.tool.skipped'),
  );
}

export async function runAgent(d: AgentDeps): Promise<AgentOutcome> {
  const mode = modeOf(d.modelParams);
  const toolNames = new Set(d.tools.map((x) => x.function.name));
  const system = mode === 'json' ? `${d.systemPrompt}\n\n${t('ai.prompt.jsonMode', { tools: JSON.stringify(d.tools) })}` : d.systemPrompt;
  const messages: ChatMessage[] = [
    { role: 'system', content: system },
    ...(d.dialog ? [{ role: 'user', content: d.dialog.text }, { role: 'assistant', content: d.dialog.reply }] as ChatMessage[] : []),
    { role: 'user', content: [d.recent?.length ? t('ai.prompt.recent', { list: d.recent.map((x) => `- ${x}`).join('\n') }) : '', userMessage(d.context, d.text)].filter(Boolean).join('\n\n') },
  ];
  const usage: Usage = { model: d.model, requests: 0 };
  let lastError = '';

  for (let attempt = 0; attempt <= MAX_RETRIES; attempt++) {
    if (d.signal?.aborted) throw new AiError('cancelled');
    const r = await d.chat(buildBody(d, messages), d.signal);
    usage.requests++;
    if (r.model) usage.model = r.model;
    if (typeof r.usage?.cost === 'number') usage.cost = (usage.cost ?? 0) + r.usage.cost;

    const p = parseResponse(r, mode, toolNames);
    if (p.calls.length === 0 && p.errors.size === 0) {
      // Модель ответила текстом без действий (например, «не понимаю, какой столбец»).
      const reply = p.text.slice(0, 500);
      // Вопрос — не отказ: пользователь отвечает прямо в строке команд, и разговор продолжается.
      return { kind: 'noAction', message: !reply ? t('ai.empty') : t(reply.includes('?') ? 'ai.question' : 'ai.noAction', { text: reply }), reply: reply || undefined, ...usage };
    }

    let failed = -1;
    let error = '';
    let steps: string[] = [];
    if (p.errors.size) {
      failed = Math.min(...p.errors.keys());
      error = p.errors.get(failed)!;
    } else {
      p.calls = withActiveSheet(p.calls, d.tools, d.context.activeSheet);
      const c = await d.check(p.calls);
      if (c.ok) return { kind: 'calls', calls: p.calls, steps: c.steps, ...usage };
      // Не передаём наружу артикул или доступное количество из ошибки и не предлагаем
      // модели обходить ограничения остатка, меняя количество либо тип операции.
      if (c.error.code?.startsWith('stock') || c.error.code==='manualSimilarity' || c.error.code==='chooseName') {
        return {kind:'failed',message:c.error.message,final:true,...usage};
      }
      if (c.error.code && ASK_CODES.has(c.error.code) && c.error.options?.length) return { kind: 'ask', calls: p.calls, error: c.error, ...usage };
      failed = c.index;
      error = c.error.message;
      // Шаги до ошибки прошли — покажем модели их описания (пробный прогон до ошибки).
      if (failed > 0) {
        const before = await d.check(p.calls.slice(0, failed));
        if (before.ok) steps = before.steps;
      }
    }
    lastError = t('ai.stepError', { n: failed + 1, error });
    if (attempt === MAX_RETRIES) break;

    // Сообщаем модели результат проверки и просим прислать исправленный план целиком.
    const fb = feedback(p.calls.length, failed, error, steps);
    if (mode === 'tools') {
      messages.push({ role: 'assistant', content: p.text || null, tool_calls: p.toolCalls });
      p.toolCalls.forEach((tc, i) => messages.push({ role: 'tool', tool_call_id: tc.id, content: fb[i] }));
      messages.push({ role: 'user', content: t('ai.prompt.retry') });
    } else {
      messages.push({ role: 'assistant', content: p.text });
      messages.push({ role: 'user', content: `${fb.map((x, i) => `${i + 1}. ${x}`).join('\n')}\n${t('ai.prompt.retry')}` });
    }
  }
  return { kind: 'failed', message: t('ai.failed', { error: lastError }), ...usage };
}
