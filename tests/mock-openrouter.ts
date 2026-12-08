// Подменный OpenRouter для автотестов: настоящий HTTP-сервер на 127.0.0.1, реальная сеть не
// используется. Ответы на /chat/completions задаются очередью; все запросы записываются.
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import type { AddressInfo } from 'node:net';

export interface Recorded {
  method: string;
  path: string;
  headers: IncomingMessage['headers'];
  body: string;
  json: Record<string, unknown> | null;
}

export interface Reply {
  status?: number;
  body?: unknown;
  headers?: Record<string, string>;
  /** Задержка ответа, мс (для таймаута и кнопки «Остановить»). */
  delay?: number;
  /** Оборвать соединение без ответа — как при отключённом интернете. */
  drop?: boolean;
}

let toolSeq = 0;

/** Ответ модели с вызовами операций: [['moveColumns', {...}], ...]. */
export function toolReply(calls: [string, unknown][], cost = 0.0004, model = 'mock/model'): Reply {
  return {
    body: {
      id: 'gen-1',
      model,
      choices: [
        {
          finish_reason: 'tool_calls',
          message: {
            role: 'assistant',
            content: null,
            tool_calls: calls.map(([name, args]) => ({ id: `call_${++toolSeq}`, type: 'function', function: { name, arguments: JSON.stringify(args) } })),
          },
        },
      ],
      usage: { prompt_tokens: 3000, completion_tokens: 80, total_tokens: 3080, cost },
    },
  };
}

export function textReply(text: string): Reply {
  return { body: { model: 'mock/model', choices: [{ finish_reason: 'stop', message: { role: 'assistant', content: text } }], usage: { cost: 0.0001 } } };
}

export const MOCK_MODELS = [
  {
    id: 'mock/model',
    name: 'Mock: Model',
    pricing: { prompt: '0.0000001', completion: '0.0000005' },
    context_length: 100000,
    supported_parameters: ['tools', 'tool_choice', 'max_tokens', 'reasoning', 'response_format', 'structured_outputs'],
  },
  { id: 'mock/free:free', name: 'Mock: Free', pricing: { prompt: '0', completion: '0' }, context_length: 8000, supported_parameters: ['tools', 'temperature'] },
  { id: 'mock/json-only', name: 'Mock: JSON', pricing: { prompt: '0.0000002', completion: '0.0000002' }, context_length: 8000, supported_parameters: ['response_format', 'temperature'] },
  { id: 'mock/plain', name: 'Mock: Plain', pricing: { prompt: '0.0000001', completion: '0.0000001' }, context_length: 8000, supported_parameters: ['temperature'] },
  { id: 'openrouter/auto', name: 'Auto', pricing: { prompt: '-1', completion: '-1' }, context_length: 8000, supported_parameters: ['tools'] },
];

export class MockOpenRouter {
  requests: Recorded[] = [];
  replies: Reply[] = [];
  /** Ответ, если очередь пуста. */
  fallback: Reply = { status: 500, body: { error: { code: 500, message: 'no reply queued' } } };
  /** Для всех запросов — как «нет интернета». */
  offline = false;
  private server: Server | null = null;

  get chats(): Recorded[] {
    return this.requests.filter((r) => r.path.endsWith('/chat/completions'));
  }

  async start(): Promise<string> {
    this.server = createServer((req, res) => this.handle(req, res));
    await new Promise<void>((r) => this.server!.listen(0, '127.0.0.1', r));
    return `http://127.0.0.1:${(this.server.address() as AddressInfo).port}/api/v1`;
  }

  async stop(): Promise<void> {
    this.server?.closeAllConnections();
    await new Promise<void>((r) => this.server?.close(() => r()) ?? r());
  }

  reset(): void {
    this.requests = [];
    this.replies = [];
    this.offline = false;
  }

  private handle(req: IncomingMessage, res: ServerResponse): void {
    let body = '';
    req.on('data', (c) => (body += c));
    req.on('end', async () => {
      let json: Record<string, unknown> | null = null;
      try {
        json = body ? JSON.parse(body) : null;
      } catch {
        json = null;
      }
      const path = (req.url ?? '').split('?')[0];
      this.requests.push({ method: req.method ?? '', path, headers: req.headers, body, json });
      if (this.offline) return req.socket.destroy();
      let reply: Reply;
      if (path.endsWith('/models')) reply = { body: { data: MOCK_MODELS } };
      else if (path.endsWith('/key')) {
        reply =
          req.headers.authorization === 'Bearer bad'
            ? { status: 401, body: { error: { code: 401, message: 'User not found.' } } }
            : { body: { data: { label: 'тест', usage: 0.0123, limit: 3, limit_remaining: 2.9877, is_free_tier: false } } };
      } else reply = this.replies.shift() ?? this.fallback;
      if (reply.drop) return req.socket.destroy();
      if (reply.delay) await new Promise((r) => setTimeout(r, reply.delay));
      if (res.destroyed) return;
      res.writeHead(reply.status ?? 200, { 'Content-Type': 'application/json', ...reply.headers });
      res.end(JSON.stringify(reply.body ?? {}));
    });
  }
}
