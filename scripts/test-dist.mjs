// Прогоняет e2e-тесты на собранной программе dist/win-unpacked/Perestanovshchik.exe
// (после npm run dist или npm run dist:dir): проверяет, что в упакованной версии
// находятся ядро, файлы ИИ и всё остальное, а не только в режиме разработки.
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { join, resolve } from 'node:path';

const root = resolve(import.meta.dirname, '..');
const exe = join(root, 'dist', 'win-unpacked', 'Perestanovshchik.exe');
if (!existsSync(exe)) {
  console.error('Нет собранной программы dist/win-unpacked/Perestanovshchik.exe. Сначала выполните: npm run dist:dir');
  process.exit(1);
}
const r = spawnSync('npx vitest run --config vitest.e2e.config.mts', {
  cwd: root,
  stdio: 'inherit',
  shell: true,
  env: { ...process.env, PEREST_E2E_EXE: exe },
});
process.exit(r.status ?? 1);
