// Главный процесс: окно, меню, диалоги файлов и запуск процесса ядра.
import { copyFileSync, existsSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { BrowserWindow, MessageChannelMain, app, dialog, ipcMain, utilityProcess, type UtilityProcess } from 'electron';
import { t } from '../core/i18n';
import type { CoreApi } from '../service/types';
import { TABLE_EXTENSIONS, isTableFile } from '../shared/formats';
import { registerAi } from './ai';
import { coreClient } from './core-client';
import { buildMenu } from './menu';

let core: UtilityProcess | null = null;
let coreReady: Promise<void>;
/** Канал главного процесса к ядру — для команд ИИ (структура книги, проверка и выполнение плана). */
let mainCore: CoreApi | null = null;

// Папка данных (настройки, рецепты, резервные копии, зашифрованный ключ ИИ):
// - автотесты — своя папка, чтобы не трогать настройки пользователя;
// - portable-версия — рядом с .exe (работает с флешки; electron-builder передаёт эту папку в PORTABLE_EXECUTABLE_DIR);
// - обычная установка — %APPDATA%\Perestanovshchik (латиницей, без пробелов).
if (process.env.PEREST_USERDATA) app.setPath('userData', process.env.PEREST_USERDATA);
else if (process.env.PORTABLE_EXECUTABLE_DIR) app.setPath('userData', join(process.env.PORTABLE_EXECUTABLE_DIR, 'Perestanovshchik-data'));
else app.setPath('userData', join(app.getPath('appData'), 'Perestanovshchik'));
// Тот же идентификатор, что у ярлыков установщика: Windows группирует окна на панели задач под нашим значком.
app.setAppUserModelId('ru.perestanovshchik.app');

function startCore(): UtilityProcess {
  const p = utilityProcess.fork(join(__dirname, 'core-host.js'), [], { serviceName: 'perestanovshchik-core', stdio: 'pipe' });
  // Вывод процесса ядра — в журнал главного процесса (виден при запуске из терминала).
  p.stdout?.on('data', (d) => process.stdout.write(`[core] ${d}`));
  p.stderr?.on('data', (d) => process.stderr.write(`[core] ${d}`));
  coreReady = new Promise((resolve, reject) => {
    const onMessage = (message: unknown) => {
      if (message === 'listening') {
        p.postMessage({ type: 'init', backupDir: join(app.getPath('userData'), t('dir.backups')) });
      } else if (message === 'ready') {
        p.removeListener('message', onMessage);
        resolve();
      }
    };
    p.on('message', onMessage);
    p.once('exit', (code) => {
      reject(new Error(`core exited: ${code}`));
      if (core === p) core = null;
      for (const win of BrowserWindow.getAllWindows()) if (!win.isDestroyed()) win.webContents.send('core-unavailable');
    });
  });
  return p;
}

/** Файл из командной строки (ассоциация с .xlsx) или из переменной PEREST_OPEN (автотесты). */
function startupFile(): string | undefined {
  if (process.env.PEREST_OPEN) return process.env.PEREST_OPEN;
  const args = process.argv.slice(app.isPackaged ? 1 : 2);
  return args.find(isTableFile);
}

function createWindow(): BrowserWindow {
  const win = new BrowserWindow({
    width: 1280,
    height: 800,
    title: t('app.title'),
    show: false,
    webPreferences: {
      preload: join(__dirname, '../preload/index.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  win.setMenu(buildMenu(win));
  win.once('ready-to-show', () => { if (!win.isDestroyed()) win.show(); });

  win.webContents.on('did-finish-load', () => {
    const f = startupFile();
    if (f) win.webContents.send('open-path', f);
  });

  // Ссылки и переходы внутри окна запрещены: программа не ходит в интернет сама.
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('will-navigate', (e) => e.preventDefault());

  if (process.env.ELECTRON_RENDERER_URL) win.loadURL(process.env.ELECTRON_RENDERER_URL);
  else win.loadFile(join(__dirname, '../renderer/index.html'));
  return win;
}

const waitingForCore = new Set<number>();
ipcMain.on('core:connect', async (e) => {
  if (e.sender.isDestroyed()) return;
  const sender = e.sender.id;
  if (waitingForCore.has(sender)) return;
  waitingForCore.add(sender);
  try {
    await coreReady;
    if (!core) throw new Error('core unavailable');
    if (e.sender.isDestroyed()) return;
    const { port1, port2 } = new MessageChannelMain();
    core.postMessage({ type: 'connect' }, [port1]);
    e.sender.postMessage('core-port', null, [port2]);
  } catch {
    if (!e.sender.isDestroyed()) e.sender.send('core-unavailable');
  } finally {
    waitingForCore.delete(sender);
  }
});

// Учебный файл: копия кладётся в «Документы» (у автотестов — в их папку данных), чтобы опыты
// не портили образец внутри программы. Если копия уже есть — открывается она, со всеми изменениями.
ipcMain.handle('demo:path', () => {
  const name = 'Демо.xlsx'; // i18n-ok: имя файла
  // В разработке getAppPath() указывает на корень проекта или на out/main — смотря как запущено.
  const dirs = app.isPackaged
    ? [join(process.resourcesPath, 'demo')]
    : [join(app.getAppPath(), 'resources', 'demo'), join(__dirname, '..', '..', 'resources', 'demo')];
  const src = dirs.map((d) => join(d, name)).find((f) => existsSync(f)) ?? join(dirs[0], name);
  const dir = process.env.PEREST_USERDATA ?? app.getPath('documents');
  const dst = join(dir, name);
  if (!existsSync(dst)) {
    mkdirSync(dir, { recursive: true });
    copyFileSync(src, dst);
  }
  return dst;
});

ipcMain.handle('dialog:open', async (e) => {
  const win = BrowserWindow.fromWebContents(e.sender)!;
  const r = await dialog.showOpenDialog(win, {
    title: t('dialog.openTitle'),
    properties: ['openFile', 'multiSelections'],
    filters: [
      { name: t('dialog.filterTables'), extensions: [...TABLE_EXTENSIONS] },
      { name: t('dialog.filterAll'), extensions: ['*'] },
    ],
  });
  return r.canceled ? null : r.filePaths;
});

ipcMain.handle('dialog:save', async (e, defaultPath: string) => {
  const win = BrowserWindow.fromWebContents(e.sender)!;
  const r = await dialog.showSaveDialog(win, {
    title: t('dialog.saveTitle'),
    defaultPath,
    filters: [{ name: t('dialog.filterXlsx'), extensions: ['xlsx'] }],
  });
  return r.canceled ? null : r.filePath;
});

// Рецепты: экспорт и импорт файлов .json.
ipcMain.handle('dialog:saveJson', async (e, defaultName: string) => {
  const win = BrowserWindow.fromWebContents(e.sender)!;
  const r = await dialog.showSaveDialog(win, {
    title: t('dialog.exportRecipes'),
    defaultPath: join(app.getPath('documents'), defaultName),
    filters: [{ name: t('dialog.filterRecipes'), extensions: ['json'] }],
  });
  return r.canceled ? null : r.filePath;
});

ipcMain.handle('dialog:openJson', async (e) => {
  const win = BrowserWindow.fromWebContents(e.sender)!;
  const r = await dialog.showOpenDialog(win, {
    title: t('dialog.importRecipes'),
    properties: ['openFile'],
    filters: [{ name: t('dialog.filterRecipes'), extensions: ['json'] }],
  });
  return r.canceled ? null : r.filePaths[0];
});

ipcMain.on('window:title', (e, title: string) => {
  if (e.sender.isDestroyed()) return;
  const win = BrowserWindow.fromWebContents(e.sender);
  if (win && !win.isDestroyed()) win.setTitle(title);
});

ipcMain.on('menu:state', (e, state: Record<string, boolean>) => {
  // При выходе последнее сообщение от уже закрытой вкладки может прийти после уничтожения окна.
  if (e.sender.isDestroyed()) return;
  const win = BrowserWindow.fromWebContents(e.sender);
  if (!win || win.isDestroyed()) return;
  const menu = buildMenu(win,state);
  if (!win.isDestroyed() && !e.sender.isDestroyed()) win.setMenu(menu);
});

app.whenReady().then(() => {
  core = startCore();
  void coreReady.then(() => {
    if (!core) return;
    const { port1, port2 } = new MessageChannelMain();
    core.postMessage({ type: 'connect' }, [port1]);
    mainCore = coreClient(port2);
  }).catch((e) => process.stderr.write(`[core] ${e.message}\n`));
  try {
    registerAi(() => {
      if (!mainCore || !core) throw new Error(t('err.coreUnavailable'));
      return mainCore;
    });
  } catch (e) {
    process.stderr.write(`[ai] ${e instanceof Error ? e.message : String(e)}\n`);
  }
  createWindow();
});

app.on('window-all-closed', () => {
  core?.kill();
  app.quit();
});
