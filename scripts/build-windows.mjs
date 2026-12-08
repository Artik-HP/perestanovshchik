import { spawnSync } from 'node:child_process';
import { copyFileSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';

const root = resolve(import.meta.dirname, '..');
const unpackedOnly = process.argv.includes('--dir');
const temp = resolve(tmpdir());

function run(command, args, cwd) {
  const result = spawnSync(command, args, { cwd, stdio: 'inherit', windowsHide: true });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(`Сборка остановилась: ${command}, код ${result.status ?? result.signal}`);
}

function stageProject(stage) {
  // Копируем только входы сборки. Вложенные dist в зависимостях нужны целиком.
  for (const entry of ['build', 'resources', 'scripts', 'src', 'package.json', 'package-lock.json', 'tsconfig.json', 'electron.vite.config.ts', 'electron-builder.yml', 'ИНСТРУКЦИЯ.md']) {
    cpSync(join(root, entry), join(stage, entry), { recursive: true });
  }
  const result = spawnSync('robocopy.exe', [
    join(root, 'node_modules'), join(stage, 'node_modules'), '/E', '/XJ', '/R:1', '/W:1',
    '/NFL', '/NDL', '/NJH', '/NJS', '/NP',
  ], { stdio: 'inherit', windowsHide: true });
  if (result.error) throw result.error;
  if (result.status === null || result.status >= 8) throw new Error(`Не удалось скопировать зависимости, код ${result.status}`);
  if (!existsSync(join(stage, 'node_modules', 'electron-vite', 'dist', 'cli.js'))) {
    throw new Error('В копии нет electron-vite. В исходной папке выполните npm ci.');
  }
}

let stage;
try {
  if (process.platform !== 'win32') throw new Error('Для этой сборки требуется Windows.');
  if (root.length > 160) {
    stage = mkdtempSync(join(temp, 'perest-build-'));
    if (stage.length > 160) throw new Error('Путь TEMP слишком длинный для NSIS. Укажите короткую папку TEMP.');
    console.log('Проект расположен по длинному пути. Собираем во временной папке.');
    stageProject(stage);
  }
  const cwd = stage ?? root;
  run(process.execPath, ['node_modules/electron-vite/dist/cli.js', 'build'], cwd);
  run(process.execPath, ['scripts/licenses.mjs'], cwd);
  run(process.execPath, [
    'node_modules/electron-builder/cli.js', '--win', '--x64', '--publish', 'never',
    ...(unpackedOnly ? ['--dir'] : []),
  ], cwd);
  if (stage) {
    const output = join(root, 'dist');
    mkdirSync(output, { recursive: true });
    const source = join(stage, 'dist');
    const unpacked = join(output, 'win-unpacked');
    if (dirname(resolve(unpacked)) !== resolve(output)) throw new Error('Некорректная папка сборки.');
    rmSync(unpacked, { recursive: true, force: true, maxRetries: 2 });
    cpSync(join(source, 'win-unpacked'), unpacked, { recursive: true });
    if (!unpackedOnly) {
      const { version } = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'));
      for (const target of ['Setup', 'Portable']) {
        const filename = `Perestanovshchik-${target}-${version}.exe`;
        copyFileSync(join(source, filename), join(output, filename));
      }
    }
  }
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
} finally {
  if (stage && dirname(resolve(stage)) === temp) {
    try {
      rmSync(stage, { recursive: true, force: true, maxRetries: 3, retryDelay: 200 });
    } catch {
      console.warn(`Не удалось очистить временную папку сборки: ${stage}`);
    }
  }
}
