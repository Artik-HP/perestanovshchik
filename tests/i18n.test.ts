// Критерий 11: все надписи — только из ru.json; в коде нет жёстко прописанного текста.
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { hasKey } from '../src/core/i18n';
import { zCondOp } from '../src/core/condition-schema';
import { MENU, MOUSE_ACTIONS } from '../src/shared/commands';
import { TOOLBAR } from '../src/renderer/components';

function files(dir: string): string[] {
  return readdirSync(dir).flatMap((f) => {
    const p = join(dir, f);
    return statSync(p).isDirectory() ? files(p) : /\.tsx?$/.test(p) ? [p] : [];
  });
}

/**
 * Строки кода без комментариев. Строки с пометкой «i18n-ok» (например, русские слова
 * в регулярном выражении) пропускаются. Номера строк сохраняются.
 */
function codeLines(s: string): string[] {
  return s
    .replace(/\/\*[\s\S]*?\*\//g, (m) => m.replace(/[^\n]/g, ''))
    .split('\n')
    .map((l) => (l.includes('i18n-ok') ? '' : l.replace(/(^|[^:'"`\\])\/\/.*$/, '$1')));
}

const LETTERS = /[A-Za-zА-Яа-яЁё]{2}/;

describe('Критерий 11: строки только из ru.json', () => {
  const all = files('src').map((f) => ({ f, s: readFileSync(f, 'utf-8') }));
  const sources = all.map((x) => x.s);

  it('все статические ключи t("…") существуют', () => {
    const missing = sources
      .flatMap((s) => [...s.matchAll(/\bt\(\s*['`]([\w.]+)['`]/g)].map((m) => m[1]))
      .filter((k) => !hasKey(k));
    expect(missing).toEqual([]);
  });

  it('все коды OpError есть в ru.json как err.<код>', () => {
    const codes = sources.flatMap((s) => [...s.matchAll(/new OpError\(\s*'(\w+)'/g)].map((m) => m[1]));
    expect(codes.length).toBeGreaterThan(10);
    expect(codes.filter((c) => !hasKey(`err.${c}`))).toEqual([]);
  });

  it('у каждого условия есть подпись cond.<op>', () => {
    expect(zCondOp.options.filter((o) => !hasKey(`cond.${o}`))).toEqual([]);
  });

  it('у каждой команды меню, кнопки и действия мышью есть подписи', () => {
    const keys = [
      ...MENU.map((m) => m.menu),
      ...MENU.flatMap((m) => m.items.flatMap((it) => (it === '-' ? [] : [`cmd.${it.cmd}`]))),
      ...TOOLBAR.filter((c) => c !== '-').flatMap((c) => [`cmd.${c}`, `tool.${c}`]),
      ...MOUSE_ACTIONS.flatMap((k) => [k, `${k}.key`]),
    ];
    expect(keys.filter((k) => !hasKey(k))).toEqual([]);
  });

  it('в коде нет строк с русскими буквами (кроме комментариев)', () => {
    const bad = all
      // Файл с пометкой «i18n-ok-file» в первой строке — грамматика (разборщик команд), а не надписи.
      .filter((x) => !x.f.includes('i18n') && !x.s.startsWith('// i18n-ok-file'))
      .flatMap((x) =>
        codeLines(x.s).flatMap((l, i) =>
          [...l.matchAll(/(['"`])((?:(?!\1)[^\\]|\\.)*[А-Яа-яЁё](?:(?!\1)[^\\]|\\.)*)\1/g)].map(
            (m) => `${x.f}:${i + 1}: ${m[0]}`,
          ),
        ),
      );
    expect(bad).toEqual([]);
  });

  it('в JSX нет текста и подсказок, написанных прямо в разметке', () => {
    const bad = all
      .filter((x) => x.f.endsWith('.tsx'))
      .flatMap((x) =>
        codeLines(x.s).flatMap((l, i) => {
          const found = [
            // <b>Текст</b>
            ...[...l.matchAll(/<[a-z][^<>]*>([^<>{}]+)<\//g)].map((m) => m[1]),
            // текст отдельной строкой между тегами: русские буквы или хотя бы два слова
            ...(/^\s*[A-Za-zА-Яа-яЁё][^{}<>()=;:'"`,]*$/.test(l) && /[А-Яа-яЁё]|[A-Za-z]+ +[A-Za-z]+/.test(l)
              ? [l.trim()]
              : []),
            // подсказки строкой, а не через t()
            ...[...l.matchAll(/\b(?:title|placeholder|aria-label|alt)="([^"]*)"/g)].map((m) => m[1]),
          ];
          return found.filter((v) => LETTERS.test(v)).map((v) => `${x.f}:${i + 1}: ${v}`);
        }),
      );
    expect(bad).toEqual([]);
  });
});
