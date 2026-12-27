// Клиент OpenRouter. Работает только в главном процессе: ключ сюда передаётся при каждом
// создании клиента и никуда не записывается — ни в журнал, ни в тексты ошибок.
//
// Коды ошибок сверены с документацией OpenRouter (раздел «Errors and Debugging», декабрь 2026):
// 400 неверный запрос, 401 ключ, 402 кредиты, 403 запрет/модерация/лимит ключа, 408 таймаут,
// 429 лимит запросов (повтор с нарастающей паузой), 502 модель недоступна или ответила
// неверно, 503 нет провайдера под требования. Ошибка может прийти и при HTTP 200 — в теле.
import { t } from '../core/i18n';

export type AiErrorCode =
  | 'offline'
  | 'badKey'
  | 'noCredits'
  | 'forbidden'
  | 'rateLimit'
  | 'modelUnavailable'
  | 'noProvider'
  | 'timeout'
  | 'badRequest'
  | 'server'
  | 'badResponse'
  | 'cancelled'
  | 'noKey';

export class AiError extends Error {
  constructor(
    public readonly code: AiErrorCode,
    /** Пояснение от OpenRouter (без ключа и заголовков). */
    public readonly details = '',
  ) {
    super(t(`ai.err.${code}`) + (details ? ` (${details})` : ''));
    this.name = 'AiError';
  }
}

export interface ChatMessage {
  role: 'system' | 'user' | 'assistant' | 'tool';
  content: string | null;
  tool_calls?: ToolCall[];
  tool_call_id?: string;
}

export interface ToolCall {
  id: string;
  type: 'function';
  function: { name: string; arguments: string };
}

export interface ChatResponse {
  model?: string;
  choices?: { message?: { content?: string | null; tool_calls?: ToolCall[] }; finish_reason?: string; error?: { code?: number; message?: string } }[];
  usage?: { prompt_tokens?: number; completion_tokens?: number; cost?: number };
  error?: { code?: number; message?: string; metadata?: Record<string, unknown> };
}

export interface ModelEntry {
  id: string;
  name: string;
  /** Цена за 1 млн токенов, $; null — цена не указана (динамические маршрутизаторы). */
  promptPrice: number | null;
  completionPrice: number | null;
  free: boolean;
  tools: boolean;
  json: boolean;
  context: number;
  params: string[];
}

export interface KeyInfo {
  label: string;
  usage: number | null;
  limit: number | null;
  limitRemaining: number | null;
  isFreeTier: boolean;
}

export interface ClientOptions {
  baseUrl: string;
  apiKey?: string;
  /** Для заголовков HTTP-Referer и X-OpenRouter-Title. */
  appUrl: string;
  appTitle: string;
  timeoutMs?: number;
  /** Сколько раз повторять при 429 (с нарастающей паузой). */
  rateLimitRetries?: number;
  /** Пауза перед повтором — подменяется в тестах. */
  sleep?: (ms: number, signal?: AbortSignal) => Promise<void>;
}

const defaultSleep = (ms: number, signal?: AbortSignal) =>
  new Promise<void>((resolve, reject) => {
    if (signal?.aborted) return reject(new AiError('cancelled'));
    const tm = setTimeout(resolve, ms);
    signal?.addEventListener('abort', () => {
      clearTimeout(tm);
      reject(new AiError('cancelled'));
    });
  });

/** Ошибка HTTP/тела → понятный код. */
export function errorFromStatus(status: number, body: ChatResponse | null): AiError {
  const msg = body?.error?.message?.slice(0, 300) ?? '';
  switch (status) {
    case 400:
    case 413:
    case 422:
      return new AiError('badRequest', msg);
    case 401:
      return new AiError('badKey');
    case 402:
      return new AiError('noCredits');
    case 403:
      return new AiError('forbidden', msg);
    case 404:
      return new AiError('modelUnavailable', msg);
    case 408:
    case 504:
      return new AiError('timeout');
    case 429:
      return new AiError('rateLimit');
    case 502:
      return new AiError('modelUnavailable', msg);
    case 503:
      return new AiError('noProvider', msg);
    default:
      return new AiError('server', status ? `${status}${msg ? `: ${msg}` : ''}` : msg);
  }
}

export class OpenRouterClient {
  constructor(private readonly o: ClientOptions) {}

  private headers(): Record<string, string> {
    const h: Record<string, string> = {
      'Content-Type': 'application/json',
      'HTTP-Referer': this.o.appUrl,
      'X-OpenRouter-Title': this.o.appTitle,
    };
    if (this.o.apiKey) h.Authorization = `Bearer ${this.o.apiKey}`;
    return h;
  }

  /** Запрос с таймаутом и отменой. Сетевые ошибки → «нет подключения». */
  private async request(path: string, init: RequestInit, signal?: AbortSignal): Promise<{ status: number; body: unknown; retryAfter: number | null }> {
    const ctl = new AbortController();
    let timedOut = false;
    const tm = setTimeout(() => {
      timedOut = true;
      ctl.abort();
    }, this.o.timeoutMs ?? 60_000);
    const onAbort = () => ctl.abort();
    signal?.addEventListener('abort', onAbort);
    try {
      const res = await fetch(`${this.o.baseUrl}${path}`, { ...init, headers: this.headers(), signal: ctl.signal });
      const text = await res.text();
      let body: unknown = null;
      try {
        body = text ? JSON.parse(text) : null;
      } catch {
        body = null;
      }
      const ra = Number(res.headers.get('retry-after'));
      return { status: res.status, body, retryAfter: Number.isFinite(ra) && ra > 0 ? ra : null };
    } catch {
      if (signal?.aborted) throw new AiError('cancelled');
      if (timedOut) throw new AiError('timeout');
      throw new AiError('offline');
    } finally {
      clearTimeout(tm);
      signal?.removeEventListener('abort', onAbort);
    }
  }

  async chat(body: Record<string, unknown>, signal?: AbortSignal): Promise<ChatResponse> {
    if (!this.o.apiKey) throw new AiError('noKey');
    const sleep = this.o.sleep ?? defaultSleep;
    const retries = this.o.rateLimitRetries ?? 3;
    for (let attempt = 0; ; attempt++) {
      const r = await this.request('/chat/completions', { method: 'POST', body: JSON.stringify(body) }, signal);
      const b = r.body as ChatResponse | null;
      if (r.status === 429 && attempt < retries) {
        // Нарастающая пауза: 2, 4, 8 с (или сколько попросил сервер, но не больше 20 с).
        await sleep(Math.min((r.retryAfter ?? 2 ** (attempt + 1)) * 1000, 20_000), signal);
        continue;
      }
      if (r.status !== 200) throw errorFromStatus(r.status, b);
      if (!b) throw new AiError('badResponse');
      // Ошибка внутри ответа 200: провайдер упал после отправки заголовков.
      const inner = b.error ?? b.choices?.[0]?.error;
      if (inner) throw errorFromStatus(inner.code ?? 0, { error: inner });
      if (!b.choices?.length) throw new AiError('badResponse');
      return b;
    }
  }

  /** Модели, умеющие вызывать инструменты или отвечать по JSON-схеме. */
  async models(signal?: AbortSignal): Promise<ModelEntry[]> {
    const r = await this.request('/models', { method: 'GET' }, signal);
    if (r.status !== 200) throw errorFromStatus(r.status, r.body as ChatResponse);
    const data = (r.body as { data?: unknown[] } | null)?.data;
    if (!Array.isArray(data)) throw new AiError('badResponse');
    const price = (v: unknown) => {
      const n = Number(v);
      // «-1» — цена динамическая; округление убирает хвосты вида 0.09999999999999999
      return Number.isFinite(n) && n >= 0 ? Math.round(n * 1e12) / 1e6 : null;
    };
    return data.flatMap((x) => {
      const m = x as { id?: string; name?: string; pricing?: { prompt?: string; completion?: string }; context_length?: number; supported_parameters?: string[] };
      // «:batch» отвечает часами — для команд, которых ждут у экрана, не годится.
      if (!m.id || m.id.endsWith(':batch')) return [];
      const params = m.supported_parameters ?? [];
      const tools = params.includes('tools');
      const json = params.includes('structured_outputs') || params.includes('response_format');
      if (!tools && !json) return [];
      const promptPrice = price(m.pricing?.prompt);
      const completionPrice = price(m.pricing?.completion);
      return [
        {
          id: m.id,
          name: m.name ?? m.id,
          promptPrice,
          completionPrice,
          free: m.id.endsWith(':free') || (promptPrice === 0 && completionPrice === 0),
          tools,
          json,
          context: m.context_length ?? 0,
          params,
        },
      ];
    });
  }

  /** «Проверить ключ»: GET /key. */
  async keyInfo(signal?: AbortSignal): Promise<KeyInfo> {
    if (!this.o.apiKey) throw new AiError('noKey');
    const r = await this.request('/key', { method: 'GET' }, signal);
    if (r.status !== 200) throw errorFromStatus(r.status, r.body as ChatResponse);
    const d = (r.body as { data?: Record<string, unknown> } | null)?.data;
    if (!d) throw new AiError('badResponse');
    const num = (v: unknown) => (typeof v === 'number' ? v : null);
    return {
      label: typeof d.label === 'string' ? d.label : '',
      usage: num(d.usage),
      limit: num(d.limit),
      limitRemaining: num(d.limit_remaining),
      isFreeTier: d.is_free_tier === true,
    };
  }
}
