// ИНСТРУКЦИЯ.md проверяется автоматически: требования ТЗ к тексту, точные названия интерфейса
// и то, что примеры команд в ней действительно понимает программа.
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import ru from '../src/i18n/ru.json';
import { commandHelp } from '../src/core/command-help';
import { parseLocal, parseCommand, type ParseContext } from '../src/core/commands';
import { MENU, keyLabel } from '../src/shared/commands';
import { helpSections, parseMarkdown } from '../src/renderer/help';

const md = readFileSync('ИНСТРУКЦИЯ.md', 'utf8');
const h2 = parseMarkdown(md)
  .filter((b) => b.kind === 'h' && b.level === 2)
  .map((b) => (b as { text: string }).text);
const section = (title: string) => {
  const s = helpSections(md).find((x) => x.title === title);
  if (!s) throw new Error(`нет раздела «${title}»`);
  // Исходный текст раздела — от его заголовка до следующего заголовка второго уровня.
  const start = md.indexOf(`## ${title}\n`);
  const next = md.indexOf('\n## ', start + 3);
  return md.slice(start, next < 0 ? undefined : next);
};
const backticks = (text: string) => [...text.matchAll(/`([^`]+)`/g)].map((m) => m[1]);

/** Названия не из программы: окна Windows и установщика, сайт, листы и столбцы учебного файла. */
const OUTSIDE = new Set([
  'Пуск',
  'Параметры',
  'Выбор папки установки',
  'Файлы Excel',
  'Далее',
  'Установить',
  'Подробнее',
  'Выполнить в любом случае',
  'Система Windows защитила ваш компьютер',
  'Открывать файлы .xlsx…',
  'Заказы',
  'Итоги',
  'Склад',
  'Цена закупки',
  'Цена продажи',
]);

describe('ИНСТРУКЦИЯ.md', () => {
  it('нет запрещённых ТЗ оборотов', () => {
    expect(md).not.toMatch(/и\s*т\.\s*[дп]\.|и так далее|аналогично|интуитивно/i);
  });

  it('разделы ТЗ на месте и в нужном порядке; «Перенос по команде» — первый из способов', () => {
    const required = [
      'Установка',
      'Первый запуск',
      'Перенос по команде',
      'Как переместить вручную',
      'Все встроенные команды с примерами',
      'Команды через ИИ',
      'Рецепты',
      'Горячие клавиши',
      'Если что-то пошло не так',
      'Ограничения программы',
    ];
    const at = required.map((r) => h2.findIndex((h) => h.startsWith(r)));
    expect(at.every((i) => i >= 0)).toBe(true);
    expect([...at].sort((a, b) => a - b)).toEqual(at);
    // Каждый вид ручного перемещения — отдельный раздел.
    expect(h2.filter((h) => h.startsWith('Как переместить вручную:')).length).toBeGreaterThanOrEqual(8);
  });

  it('каждый шаг — «Шаг N.» и сразу после него «Результат:»', () => {
    const steps = md.split(/\*\*Шаг \d+\.\*\*/).slice(1);
    expect(steps.length).toBeGreaterThan(100);
    for (const s of steps) {
      const firstLines = s.split('\n').slice(0, 3).join('\n');
      expect(firstLines, `шаг без результата: ${s.slice(0, 80)}`).toMatch(/Результат:/);
    }
    // Нумерация в каждом разделе начинается с 1 и идёт подряд.
    for (const part of md.split(/\n#{2,3} /)) {
      const nums = [...part.matchAll(/\*\*Шаг (\d+)\.\*\*/g)].map((m) => +m[1]);
      expect(nums).toEqual(nums.map((_, i) => i + 1));
    }
  });

  it('названия кнопок, окон, меню и полей — точно как в программе', () => {
    const values = new Set(Object.values(ru as Record<string, string>));
    const bad: string[] = [];
    const re = /(?:нажмите|меню|кнопк[уаи]|вкладк[уеи]|окно|окне|поле|галочк[уа])\s+((?:«[^«»]+»(?:\s*→\s*)?)+)/gi;
    for (const m of md.matchAll(re)) {
      for (const [, name] of m[1].matchAll(/«([^«»]+)»/g)) {
        if (!/[а-яё]/i.test(name) || values.has(name) || OUTSIDE.has(name)) continue;
        bad.push(name);
      }
    }
    expect(bad).toEqual([]);
  });

  it('в разделе встроенных команд есть все примеры из окна «Все встроенные команды», и программа их понимает', () => {
    const text = section('Все встроенные команды с примерами');
    const inDoc = new Set(backticks(text));
    for (const g of commandHelp()) for (const ex of g.examples) expect(inDoc.has(ex), ex).toBe(true);

    const ctx: ParseContext = {
      sheet: 'Заказы',
      headers: ['Дата', 'Клиент', 'Товар', 'Цена', 'Количество', 'Сумма', 'Статус', 'Комментарий', 'Остаток'],
      sheets: ['Заказы', 'Итоги', 'Склад', 'Архив', 'Лист2', 'Январь', 'Февраль', '2024'],
      rows: 20,
      cols: 9,
      selection: { r1: 2, c1: 1, r2: 4, c2: 2 },
      // Открыты два файла: примеры переноса между файлами называют их по части имени.
      docs: (() => {
        const sheets = ['Заказы', 'Итоги', 'Склад', 'Архив', 'Лист2', 'Январь', 'Февраль', '2024'].map((name) => ({
          name,
          rows: 20,
          cols: 9,
          headers: ['Дата', 'Клиент', 'Товар', 'Цена', 'Количество', 'Сумма', 'Статус', 'Комментарий', 'Остаток'],
        }));
        return [
          { id: 'd9', name: 'sales-order-t9.xlsx', current: true, sheets },
          { id: 'd1', name: 'sales-order-t1.xlsx', sheets },
        ];
      })(),
    };
    // Команды — это строки таблиц раздела; в тексте выше таблиц в кавычках стоят знаки условий.
    const commands = text
      .split('\n')
      .filter((l) => l.startsWith('| `'))
      .map((l) => backticks(l)[0]);
    expect(commands.length).toBeGreaterThan(50);
    const notUnderstood = commands.filter((c) => parseLocal(c, ctx).kind === 'unknown');
    expect(notUnderstood).toEqual([]);
  });

  it('раздел ИИ: 15 примеров, и встроенный разбор их не понимает — они действительно для ИИ', () => {
    const text = section('Команды через ИИ');
    const list = text.split('### 15 примеров команд для ИИ')[1].split('\n### ')[0];
    const examples = [...list.matchAll(/^\d+\.\s+`([^`]+)`/gm)].map((m) => m[1]);
    expect(examples).toHaveLength(15);
    const ctx: ParseContext = {
      sheet: 'Заказы',
      headers: ['Дата', 'Клиент', 'Товар', 'Цена', 'Количество', 'Сумма', 'Статус', 'Комментарий'],
      sheets: ['Заказы', 'Итоги', 'Склад'],
      rows: 13,
      cols: 8,
    };
    const builtin = examples.filter((e) => parseCommand(e, ctx).kind !== 'unknown');
    expect(builtin).toEqual([]);
    // Обязательные темы ТЗ.
    for (const word of ['openrouter.ai', 'Create API Key', 'Add Credits', 'бесплатно', 'Проверить ключ', 'Ctrl+Z', 'История', 'стоит'])
      expect(text, word).toContain(word);
  });

  it('все ошибки ИИ из программы описаны в «Если что-то пошло не так»', () => {
    const text = section('Если что-то пошло не так');
    for (const [k, v] of Object.entries(ru as Record<string, string>)) {
      if (!k.startsWith('ai.err.')) continue;
      // Узнаём ошибку по началу её текста (до первой точки, запятой или подстановки).
      const head = v.split(/[.,{]/)[0].slice(0, 40);
      expect(text, k).toContain(head);
    }
    expect(text).toContain('Подробнее');
    expect(text).toContain('Выполнить в любом случае');
    expect(text).toContain('Резервные копии');
  });

  it('в таблице горячих клавиш — все сочетания из меню программы', () => {
    const text = section('Горячие клавиши');
    const keys = new Set(backticks(text));
    for (const m of MENU) for (const it of m.items) if (it !== '-' && it.key) expect(keys.has(keyLabel(it.key)), it.cmd).toBe(true);
  });

  it('есть места для скриншотов', () => {
    expect((md.match(/\[СКРИНШОТ: [^\]]+\]/g) ?? []).length).toBeGreaterThanOrEqual(10);
  });
});
