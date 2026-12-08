// ИИ в главном процессе: ключ, настройки, обращения к OpenRouter.
//
// Ключ хранится ТОЛЬКО зашифрованным через Electron safeStorage (в Windows — DPAPI, привязан
// к учётной записи) в файле openrouter.key. В окно ключ не передаётся никогда: окно может только
// отдать новый ключ сюда. В обычные настройки, журналы и тексты ошибок ключ не попадает.
import { existsSync, readFileSync } from 'node:fs';
import { mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { app, ipcMain, safeStorage } from 'electron';
import { aiCommand } from '../ai/command';
import { AiError, OpenRouterClient, type ModelEntry } from '../ai/openrouter';
import { t } from '../core/i18n';
import type { CommandResult, CoreApi } from '../service/types';
import type { AiCommandRequest, AiKeyCheck, AiSettingsPatch, AiSettingsView, SampleRows } from '../shared/ai';

interface Defaults {
  model: string;
  baseUrl: string;
  maxTokens: number;
  timeoutMs: number;
  appUrl: string;
  appTitle: string;
}

interface Stored {
  enabled: boolean;
  model: string;
  modelParams: string[];
  sampleRows: SampleRows;
  consent: boolean;
}

/**
 * Папка resources/ai: рядом с программой после установки, в корне проекта при разработке
 * (запуск может идти и из out/main — тогда путь программы указывает туда).
 */
function resourcesDir(): string {
  const candidates = app.isPackaged
    ? [join(process.resourcesPath, 'ai')]
    : [join(app.getAppPath(), 'resources', 'ai'), join(__dirname, '..', '..', 'resources', 'ai')];
  return candidates.find((d) => existsSync(join(d, 'defaults.json'))) ?? candidates[0];
}

export function registerAi(core: () => CoreApi): void {
  const dir = resourcesDir();
  const defaults = JSON.parse(readFileSync(join(dir, 'defaults.json'), 'utf-8')) as Defaults;
  // Автотесты направляют программу на подменный сервер.
  const baseUrl = process.env.PEREST_OPENROUTER_URL || defaults.baseUrl;
  const settingsFile = join(app.getPath('userData'), 'ai-settings.json');
  const keyFile = join(app.getPath('userData'), 'openrouter.key');
  let current: AbortController | null = null;

  const fresh = (): Stored => ({ enabled: false, model: defaults.model, modelParams: [], sampleRows: 0, consent: false });
  let stored: Stored = fresh();
  try {
    stored = { ...fresh(), ...(JSON.parse(readFileSync(settingsFile, 'utf-8')) as Partial<Stored>) };
  } catch {
    // первого запуска нет файла — значения по умолчанию
  }
  const save = async () => {
    await mkdir(app.getPath('userData'), { recursive: true });
    await writeFile(settingsFile, JSON.stringify(stored, null, 2), 'utf-8');
  };

  /** Ключ: переменная окружения или расшифрованный файл. Только в памяти и только на время запроса. */
  const readKey = async (): Promise<string | undefined> => {
    if (process.env.OPENROUTER_API_KEY) return process.env.OPENROUTER_API_KEY;
    if (!existsSync(keyFile) || !safeStorage.isEncryptionAvailable()) return undefined;
    try {
      return safeStorage.decryptString(await readFile(keyFile));
    } catch {
      return undefined;
    }
  };
  /**
   * Ключ есть, если его можно расшифровать. Файл, зашифрованный на другом компьютере или под другой
   * учётной записью (portable-версия на флешке), считается отсутствующим — пользователь вводит ключ заново.
   */
  let keyReadable: boolean | null = null; // проверяется один раз при первом обращении и после ai:setKey
  const hasKey = () => {
    if (process.env.OPENROUTER_API_KEY) return true;
    if (keyReadable === null) {
      keyReadable = false;
      if (existsSync(keyFile) && safeStorage.isEncryptionAvailable()) {
        try {
          safeStorage.decryptString(readFileSync(keyFile));
          keyReadable = true;
        } catch {
          // зашифрован на другом компьютере — ключ нужно ввести заново
        }
      }
    }
    return keyReadable;
  };

  const view = (): AiSettingsView => ({
    enabled: stored.enabled && hasKey() && stored.consent,
    model: stored.model,
    defaultModel: defaults.model,
    sampleRows: stored.sampleRows,
    consent: stored.consent,
    hasKey: hasKey(),
    keyFromEnv: !!process.env.OPENROUTER_API_KEY,
  });

  const client = (apiKey?: string) =>
    new OpenRouterClient({ baseUrl, apiKey, appUrl: defaults.appUrl, appTitle: defaults.appTitle, timeoutMs: defaults.timeoutMs });

  const systemPrompt = () => readFile(join(dir, 'system-prompt.md'), 'utf-8'); // читается при каждой команде — правится без пересборки

  ipcMain.handle('ai:settings', () => view());

  ipcMain.handle('ai:setSettings', async (_e, p: AiSettingsPatch) => {
    if (p.consent !== undefined) stored.consent = p.consent;
    if (p.enabled !== undefined) {
      if (p.enabled && !hasKey()) throw new Error(t('ai.err.noKey'));
      if (p.enabled && !stored.consent) throw new Error(t('ai.err.needConsent'));
      stored.enabled = p.enabled;
    }
    if (p.model !== undefined && p.model.trim() && p.model.trim() !== stored.model) {
      stored.model = p.model.trim();
      stored.modelParams = p.modelParams ?? [];
    } else if (p.modelParams) stored.modelParams = p.modelParams;
    if (p.sampleRows !== undefined) stored.sampleRows = p.sampleRows;
    await save();
    return view();
  });

  ipcMain.handle('ai:setKey', async (_e, key: string | null) => {
    if (key === null || !key.trim()) {
      await rm(keyFile, { force: true });
      keyReadable = false;
      stored.enabled = false;
      await save();
      return view();
    }
    if (!safeStorage.isEncryptionAvailable()) throw new Error(t('ai.err.noEncryption'));
    await mkdir(app.getPath('userData'), { recursive: true });
    await writeFile(keyFile, safeStorage.encryptString(key.trim()));
    keyReadable = true;
    return view();
  });

  ipcMain.handle('ai:checkKey', async (): Promise<AiKeyCheck> => {
    try {
      const k = await client(await readKey()).keyInfo();
      const money = (v: number | null) => (v === null ? t('ai.key.unlimited') : `$${v.toFixed(2)}`);
      return { ok: true, message: t('ai.key.ok', { label: k.label || '—', usage: `$${(k.usage ?? 0).toFixed(4)}`, remaining: money(k.limitRemaining) }) };
    } catch (e) {
      return { ok: false, message: e instanceof AiError ? e.message : t('ai.err.server') };
    }
  });

  let modelsCache: ModelEntry[] | null = null;
  const models = async () => (modelsCache ??= await client().models());

  ipcMain.handle('ai:models', async () => {
    try {
      return { ok: true, models: await models() };
    } catch (e) {
      return { ok: false, message: e instanceof AiError ? e.message : t('ai.err.server') };
    }
  });

  ipcMain.handle('ai:cancel', () => {
    current?.abort();
  });

  ipcMain.handle('ai:command', async (_e, req: AiCommandRequest): Promise<CommandResult> => {
    const key = await readKey();
    if (!key) return { ok: false, kind: 'ai', message: t('ai.err.noKey'), code: 'noKey' };
    current?.abort();
    const ctl = new AbortController();
    current = ctl;
    try {
      // Возможности модели (tools, temperature…) — из списка моделей; один раз, затем запоминаются.
      if (stored.modelParams.length === 0) {
        try {
          const m = (await models()).find((x) => x.id === stored.model);
          if (m) {
            stored.modelParams = m.params;
            await save();
          }
        } catch {
          // список недоступен — запрос уйдёт без уточнения параметров
        }
      }
      const or = client(key);
      return await aiCommand(
        {
          core: core(),
          chat: (body, signal) => or.chat(body, signal),
          model: stored.model,
          modelParams: stored.modelParams,
          sampleRows: stored.sampleRows,
          maxTokens: defaults.maxTokens,
          systemPrompt: await systemPrompt(),
          signal: ctl.signal,
        },
        req,
      );
    } finally {
      if (current === ctl) current = null;
    }
  });
}
