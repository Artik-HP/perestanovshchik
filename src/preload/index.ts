// Мост между окном и главным процессом. В окно попадает только узкий набор функций.
import { contextBridge, ipcRenderer, webUtils } from 'electron';
import type { CommandResult } from '../service/types';
import type { AiCommandRequest, AiConnectResult, AiKeyCheck, AiModelView, AiSettingsPatch, AiSettingsView } from '../shared/ai';

// Порт к процессу ядра передаём в окно через postMessage (MessagePort нельзя отдать через contextBridge).
ipcRenderer.on('core-port', (e) => {
  window.postMessage('core-port', '*', e.ports);
});
ipcRenderer.on('core-unavailable', () => window.postMessage('core-unavailable', '*'));

// Путь, переданный при запуске, может прийти раньше подписки React.
const waitingPaths: string[] = [];
let openPathListener: ((path: string) => void) | undefined;
ipcRenderer.on('open-path', (_event, path: string) => {
  if (openPathListener) openPathListener(path);
  else waitingPaths.push(path);
});

const api = {
  connectCore: (): void => ipcRenderer.send('core:connect'),
  openDialog: (): Promise<string[] | null> => ipcRenderer.invoke('dialog:open'),
  saveDialog: (defaultPath: string): Promise<string | null> => ipcRenderer.invoke('dialog:save', defaultPath),
  saveJsonDialog: (defaultName: string): Promise<string | null> => ipcRenderer.invoke('dialog:saveJson', defaultName),
  openJsonDialog: (): Promise<string | null> => ipcRenderer.invoke('dialog:openJson'),
  demoPath: (): Promise<string> => ipcRenderer.invoke('demo:path'),
  pathForFile: (f: File): string => webUtils.getPathForFile(f),
  setTitle: (title: string): void => ipcRenderer.send('window:title', title),
  setMenuState: (state: Record<string, boolean>): void => ipcRenderer.send('menu:state', state),
  onMenu: (cb: (cmd: string) => void): void => {
    ipcRenderer.on('menu', (_e, cmd: string) => cb(cmd));
  },
  onOpenPath: (cb: (path: string) => void): (() => void) => {
    openPathListener = cb;
    for (const path of waitingPaths.splice(0)) cb(path);
    return () => {
      if (openPathListener === cb) openPathListener = undefined;
    };
  },
  // ИИ: ключ можно только отдать главному процессу — получить его обратно нельзя.
  ai: {
    settings: (): Promise<AiSettingsView> => ipcRenderer.invoke('ai:settings'),
    setSettings: (p: AiSettingsPatch): Promise<AiSettingsView> => ipcRenderer.invoke('ai:setSettings', p),
    setKey: (key: string | null): Promise<AiSettingsView> => ipcRenderer.invoke('ai:setKey', key),
    checkKey: (): Promise<AiKeyCheck> => ipcRenderer.invoke('ai:checkKey'),
    /** Проверить ключ, сохранить и включить ИИ (согласие дано в окне). null — уже сохранённый ключ. */
    connect: (key: string | null): Promise<AiConnectResult> => ipcRenderer.invoke('ai:connect', key),
    openKeysPage: (): Promise<void> => ipcRenderer.invoke('ai:openKeysPage'),
    models: (): Promise<{ ok: true; models: AiModelView[] } | { ok: false; message: string }> => ipcRenderer.invoke('ai:models'),
    command: (req: AiCommandRequest): Promise<CommandResult> => ipcRenderer.invoke('ai:command', req),
    cancel: (): Promise<void> => ipcRenderer.invoke('ai:cancel'),
  },
};

export type Api = typeof api;
contextBridge.exposeInMainWorld('api', api);
