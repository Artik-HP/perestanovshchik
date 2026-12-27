// Собирает build/licenses/THIRD-PARTY-LICENSES.txt — тексты лицензий всех библиотек,
// которые попадают в установщик (production-зависимости), плюс Electron.
// Запускается перед каждой сборкой (npm run dist), поэтому список всегда актуален.
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';

const root = resolve(import.meta.dirname, '..');
const out = join(root, 'build', 'licenses');
mkdirSync(out, { recursive: true });

/** Папка пакета так, как её найдёт Node: node_modules рядом, затем выше по дереву. */
function locate(name, from) {
  for (let d = from; d.startsWith(root); d = resolve(d, '..')) {
    const c = join(d, 'node_modules', name);
    if (existsSync(join(c, 'package.json'))) return c;
    if (d === root) break;
  }
  return null;
}

// Всё, что попадает в программу: production-зависимости со всеми вложенными, React (встроен
// в окно сборщиком Vite) и сам Electron (Chromium, Node.js).
const rootPkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf-8'));
const queue = [...Object.keys(rootPkg.dependencies ?? {}), 'react', 'react-dom', 'electron'].map((n) => [n, root]);
const dirs = [];
const visited = new Set();
while (queue.length) {
  const [name, from] = queue.shift();
  if (name.startsWith('@napi-rs/')) continue; // холст для pdf.js в сборку не входит (electron-builder.yml)
  const dir = locate(name, from);
  if (!dir || visited.has(dir)) continue;
  visited.add(dir);
  dirs.push(dir);
  if (name === 'electron') continue; // зависимости Electron — инструменты загрузки, в программу не входят
  const p = JSON.parse(readFileSync(join(dir, 'package.json'), 'utf-8'));
  for (const dep of Object.keys({ ...p.dependencies, ...p.optionalDependencies })) queue.push([dep, dir]);
}

const licenseFile = (dir) => readdirSync(dir).find((f) => /^(licen[cs]e|copying)(\.|$|-)/i.test(f));

const seen = new Set();
const parts = [];
const summary = [];
for (const dir of dirs.sort()) {
  const pj = join(dir, 'package.json');
  if (!existsSync(pj)) continue;
  const p = JSON.parse(readFileSync(pj, 'utf-8'));
  const id = `${p.name}@${p.version}`;
  if (seen.has(id)) continue;
  seen.add(id);
  const lic = typeof p.license === 'string' ? p.license : (p.license?.type ?? 'см. текст');
  summary.push(`${id} — ${lic}`);
  const f = licenseFile(dir);
  const text = f ? readFileSync(join(dir, f), 'utf-8').trim() : `(файла лицензии в пакете нет; лицензия: ${lic})`;
  parts.push(`${'='.repeat(78)}\n${id}\nЛицензия: ${lic}\n${'='.repeat(78)}\n\n${text}\n`);
}

const header = [
  'Перестановщик таблиц — лицензии сторонних библиотек',
  '',
  'Программа распространяется по лицензии GNU GPL v3 (файл LICENSE-GPL-3.0.txt),',
  'потому что использует HyperFormula под лицензией GPLv3.',
  '',
  'Состав:',
  ...summary.map((s) => `  ${s}`),
  '',
  '',
].join('\n');
writeFileSync(join(out, 'THIRD-PARTY-LICENSES.txt'), header + parts.join('\n'), 'utf-8');
console.log(`Лицензии: ${summary.length} пакетов → build/licenses/THIRD-PARTY-LICENSES.txt`);
