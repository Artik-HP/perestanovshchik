// Канал главного процесса к процессу ядра — тот же протокол, что у окна: { id, method, args }.
import type { MessagePortMain } from 'electron';
import type { CoreApi, ErrorDTO } from '../service/types';

export class CoreCallError extends Error {
  constructor(public readonly dto: ErrorDTO) {
    super(dto.message);
  }
}

export function coreClient(port: MessagePortMain): CoreApi {
  let seq = 0;
  const pending = new Map<number, { resolve: (v: unknown) => void; reject: (e: unknown) => void }>();
  port.on('message', (e) => {
    const m = e.data as { id: number; result?: unknown; error?: ErrorDTO };
    const p = pending.get(m.id);
    if (!p) return;
    pending.delete(m.id);
    if (m.error) p.reject(new CoreCallError(m.error));
    else p.resolve(m.result);
  });
  port.start();
  return new Proxy({} as CoreApi, {
    get: (_t, method: string) =>
      (...args: unknown[]) =>
        new Promise((resolve, reject) => {
          const id = ++seq;
          pending.set(id, { resolve, reject });
          port.postMessage({ id, method, args });
        }),
  });
}
