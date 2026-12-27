// Подсказки при наведении и кнопки «?»: у каждого места, где они подключены, есть тексты в ru.json.
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { hasKey } from '../src/core/i18n';
import ru from '../src/i18n/ru.json';
import { MENU } from '../src/shared/commands';
import { TOOLBAR } from '../src/renderer/components';
import { tipContent } from '../src/renderer/tips';

const dir = 'src/renderer';
const files = readdirSync(dir, { recursive: true, withFileTypes: false }) as string[];
const sources = files.filter((f) => /\.tsx$/.test(String(f))).map((f) => readFileSync(join(dir, String(f)), 'utf-8'));
const all = sources.join('\n');

const has = (id: string) => hasKey(`tip.${id}.text`);

describe('Подсказки', () => {
  it('у каждого кода в разметке есть название и текст', () => {
    const ids = new Set<string>();
    for (const m of all.matchAll(/data-tip="([\w.-]+)"/g)) ids.add(m[1]);
    for (const m of all.matchAll(/data-tip=\{[^}]*?'([\w.-]+)'/g)) ids.add(m[1]);
    for (const m of all.matchAll(/<HelpDot id="([\w.-]+)"/g)) ids.add(m[1]);
    for (const m of all.matchAll(/help: '([\w.-]+)'/g)) ids.add(m[1]);
    expect(ids.size).toBeGreaterThan(40);
    const missing = [...ids].filter((id) => !has(id) || !hasKey(`tip.${id}.title`));
    expect(missing).toEqual([]);
  });

  it('у каждой команды панели, меню «Данные» и контекстного меню есть подсказка', () => {
    const data = MENU.find((m) => m.menu === 'menu.data')!.items.flatMap((it) => (it === '-' ? [] : [it.cmd]));
    const context = ['cut', 'copy', 'paste', 'pasteShift', 'rowsUp', 'rowsDown', 'colsLeft', 'colsRight', 'toStart', 'toEnd', 'swap', 'sendToOther', 'copyToOther', 'undo', 'redo'];
    const cmds = [...TOOLBAR.filter((c) => c !== '-'), ...data, ...context];
    expect(cmds.filter((c) => !has(`cmd.${c}`))).toEqual([]);
  });

  it('у каждого окна с testId есть подсказка «?» в заголовке', () => {
    const ids = new Set<string>();
    for (const m of all.matchAll(/testId="([\w-]+)"/g)) ids.add(m[1]);
    // Окно «Разложить» и «Сгруппировать» собираются одним выражением.
    ids.add('split-sheets');
    ids.add('group-rows');
    // Служебные поля, у которых testId не относится к окну.
    ids.delete('address-field');
    const missing = [...ids].filter((id) => !has(`dlg.${id}`));
    expect(missing).toEqual([]);
  });

  it('подсказки таблицы: угол, заголовки, ячейка и рамка', () => {
    for (const id of ['corner', 'colHeader', 'rowHeader', 'cell', 'edge']) expect(has(`grid.${id}`), id).toBe(true);
  });

  it('tipContent собирает название, текст, подсказку «как» и клавишу', () => {
    const c = tipContent('cmd.undo', 'Ctrl+Z')!;
    expect(c.title).toBe('Отменить');
    expect(c.text.length).toBeGreaterThan(20);
    expect(c.how.length).toBeGreaterThan(10);
    expect(c.key).toBe('Ctrl+Z');
    expect(tipContent('нет.такого')).toBeNull();
  });

  it('тексты подсказок: нет лишней латиницы, у каждого текста есть название, нет пустых', () => {
    const allowed = new Set(['Ctrl', 'Shift', 'Alt', 'Esc', 'Enter', 'Tab', 'Excel', 'CSV', 'OpenRouter', 'openrouter', 'xlsx', 'mxl', 'ODF', 'PDF', 'Word', 'HTML', 'TXT']);
    const bad: string[] = [];
    for (const [k, v] of Object.entries(ru)) {
      if (!k.startsWith('tip.')) continue;
      const s = String(v);
      expect(s.trim(), k).not.toBe('');
      if (k.endsWith('.text')) expect(hasKey(k.replace(/\.text$/, '.title')), `${k}: нет названия`).toBe(true);
      const words = (s.match(/[A-Za-z]{3,}/g) ?? []).filter((w) => !allowed.has(w));
      if (words.length) bad.push(`${k}: ${words.join(', ')}`);
    }
    expect(bad).toEqual([]);
  });

  it('карточка не длиннее разумного: текст до 300 знаков, «как» до 320', () => {
    const long = Object.entries(ru).filter(([k, v]) => (k.endsWith('.text') && k.startsWith('tip.') && String(v).length > 300) || (k.endsWith('.how') && k.startsWith('tip.') && String(v).length > 320));
    expect(long.map(([k, v]) => `${k} (${String(v).length})`)).toEqual([]);
  });
});
