// Вызовы процесса ядра через MessagePort. Окно не знает ни про HyperFormula, ни про ExcelJS.
import type { CoreApi, ErrorDTO } from '../service/types';
import type { Api } from '../preload/index';
import { t } from '../core/i18n';

declare global {
  interface Window {
    api: Api;
  }
}

export class CoreError extends Error {
  constructor(public readonly dto: ErrorDTO) {
    super(dto.message);
  }
}

let seq = 0;
let disconnected = false;
const pending = new Map<number, { resolve: (v: unknown) => void; reject: (e: unknown) => void }>();

const unavailable = () => new CoreError({ code: 'coreUnavailable', message: t('err.coreUnavailable') });
const portReady = new Promise<MessagePort>((resolve, reject) => {
  let connected = false;
  const failed = () => {
    window.clearInterval(retry);
    disconnected = true;
    const error = unavailable();
    reject(error);
    for (const job of pending.values()) job.reject(error);
    pending.clear();
  };
  const retry = window.setInterval(() => window.api.connectCore(), 1000);
  const timer = window.setTimeout(failed, 25_000);
  window.addEventListener('message', (e) => {
    if (e.source !== window) return;
    if (e.data === 'core-unavailable') {
      window.clearTimeout(timer);
      failed();
      return;
    }
    if (e.data !== 'core-port' || !e.ports[0]) return;
    if (connected || disconnected) {
      e.ports[0].close();
      return;
    }
    connected = true;
    window.clearInterval(retry);
    window.clearTimeout(timer);
    const port = e.ports[0];
    port.onmessage = (ev) => {
      const { id, result, error } = ev.data as { id: number; result?: unknown; error?: ErrorDTO };
      const p = pending.get(id);
      if (!p) return;
      pending.delete(id);
      if (error) p.reject(new CoreError(error));
      else p.resolve(result);
    };
    port.start();
    resolve(port);
  });
  window.api.connectCore();
});

async function call(method: string, args: unknown[]): Promise<unknown> {
  const port = await portReady;
  if (disconnected) throw unavailable();
  const id = ++seq;
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject });
    port.postMessage({ id, method, args });
  });
}

export const core = new Proxy({} as CoreApi, {
  get: (_t, method: string) => (...args: unknown[]) => call(method, args),
});
