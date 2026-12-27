// Процесс ядра. Получает MessagePort от главного процесса и отвечает на вызовы методов CoreService.
import type { MessagePortMain } from 'electron';
import { errorDTO, CoreService } from '../service/service';
import type { CoreApi } from '../service/types';

const methods = new Set<string>([
  'open', 'close', 'doc', 'layout', 'viewport', 'cellInfo', 'stats', 'execute', 'undo', 'redo', 'undoTo',
  'transfer', 'keyTransfer', 'keyPreview', 'exportKeyReport', 'conditionToNewFile', 'command', 'completions', 'listRecipes',
  'saveRecipe', 'deleteRecipe', 'aiContext', 'aiTools', 'checkCalls', 'matchValues', 'aiTransfer', 'runRecipe',
  'exportRecipes', 'importRecipes', 'addPresetRecipes', 'history', 'suggestSavePath', 'save',
  'listPhrases', 'savePhrase', 'deletePhrase', 'checkpoint', 'recoveryList', 'restoreRecovery',
] satisfies (keyof CoreApi)[]);

let service: CoreService | null = null;

interface Request {
  id: number;
  method: string;
  args: unknown[];
}

function scheduleRecovery(core: CoreService) {
  const override = Number(process.env.PEREST_RECOVERY_INTERVAL_MS);
  const delay = Number.isFinite(override) && override > 0 ? Math.max(250, override) : 120_000;
  const tick = () => setTimeout(async () => {
    try {
      await core.checkpoint();
    } catch (e) {
      console.warn('recovery:', e);
    } finally {
      tick();
    }
  }, delay).unref();
  tick();
}

process.parentPort.on('message', (e) => {
  const msg = e.data as { type: string; backupDir?: string };
  if (msg.type === 'init') {
    service = new CoreService(msg.backupDir!, undefined, true);
    scheduleRecovery(service);
    process.parentPort.postMessage('ready');
    return;
  }
  if (msg.type === 'connect') {
    const port: MessagePortMain = e.ports[0];
    port.on('message', async (ev) => {
      const req = ev.data as Request;
      try {
        if (!service || !methods.has(req.method) || !Array.isArray(req.args)) throw new Error('unknown core method');
        const fn = (service as unknown as Record<string, (...a: unknown[]) => Promise<unknown>>)[req.method];
        const result = await fn.apply(service, req.args);
        port.postMessage({ id: req.id, result });
      } catch (err) {
        port.postMessage({ id: req.id, error: errorDTO(err) });
      }
    });
    port.start();
  }
});

// Отвечаем после установки обработчика, чтобы не потерять инициализацию при холодном старте.
process.parentPort.postMessage('listening');
