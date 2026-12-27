// Заготовки: готовые команды с местами для выбора («{Столбец:column} после {После какого:column}»).
//
// Заготовка — это обычная команда словами. Окно подставляет выбранное и отдаёт готовый текст
// строке команд, поэтому заготовка умеет ровно то же, что и команда, и отменяется так же.
// Тексты — в ru.json: tpl.<группа>.title и tpl.<группа>.items («Название ~ команда», через «|»).
import { t } from './i18n';

export const TEMPLATE_GROUPS = ['columns', 'rows', 'sort', 'condition', 'tidy', 'reshape', 'ranges', 'sheets', 'keys', 'files', 'stock'] as const;
export type TemplateGroup = (typeof TEMPLATE_GROUPS)[number];

const SLOT_TYPES = ['column', 'columns', 'sheet', 'file', 'rows', 'number', 'text', 'range', 'cell', 'choice', 'store'] as const;
export type SlotType = (typeof SLOT_TYPES)[number];

export interface Slot {
  name: string;
  type: SlotType;
  /** Для choice — варианты; для остальных — значение по умолчанию. */
  options: string[];
}

export interface Template {
  id: string;
  group: TemplateGroup;
  title: string;
  /** Команда с местами {…}. */
  command: string;
  slots: Slot[];
}

/** Что известно о таблице — для списков выбора и значений по умолчанию. */
export interface TemplateEnv {
  columns: string[];
  sheet: string;
  sheets: string[];
  /** Другие открытые файлы. */
  files: string[];
  /** Выделенное: номера строк «3-7», адрес «B2:C5», столбцы. */
  rows: string;
  range: string;
  selectedColumns: string[];
}

const SLOT = /\{([^{}:]+):([a-z]+)(?::([^{}]*))?\}/g;

export function templates(): Template[] {
  return TEMPLATE_GROUPS.flatMap((group) =>
    t(`tpl.${group}.items`)
      .split('|')
      .map((item, i) => {
        const [title, command] = item.split(' ~ ');
        const slots = [...command.matchAll(SLOT)].map((m) => ({ name: m[1], type: m[2] as SlotType, options: (m[3] ?? '').split('/').filter(Boolean) }));
        return { id: `${group}-${i + 1}`, group, title, command, slots };
      }),
  );
}

/** Название в кавычках: пробелы, запятые и «и» внутри него не ломают команду. */
export const quoted = (s: string) => (s.includes('»') ? `"${s}"` : `«${s}»`);

/** Значения по умолчанию: одинаковые места получают разные столбцы, листы — не текущий. */
export function templateDefaults(tpl: Template, env: TemplateEnv): Record<string, string[]> {
  const out: Record<string, string[]> = {};
  const others = env.sheets.filter((s) => s !== env.sheet);
  let col = 0;
  for (const s of tpl.slots) {
    const preset = s.options[0] ?? '';
    // Название из заготовки («Остаток»), если такой столбец есть, иначе — следующий по порядку.
    const wanted = env.columns.find((c) => c.toLowerCase() === preset.toLowerCase());
    const next = env.columns[Math.min(col, env.columns.length - 1)] ?? '';
    switch (s.type) {
      case 'column':
        out[s.name] = [wanted ?? next];
        col++;
        break;
      case 'columns':
        out[s.name] = env.selectedColumns.length ? env.selectedColumns : [next];
        col++;
        break;
      case 'sheet':
        out[s.name] = [preset || others[0] || env.sheet];
        break;
      case 'file':
        out[s.name] = [env.files[0] ?? ''];
        break;
      case 'rows':
        out[s.name] = [env.rows];
        break;
      case 'range':
        out[s.name] = [env.range];
        break;
      default:
        out[s.name] = [preset];
    }
  }
  return out;
}

/** Готовая команда; null — заполнено не всё. */
export function fillTemplate(tpl: Template, values: Record<string, string[]>): string | null {
  let ready = true;
  const text = tpl.command.replace(SLOT, (_, name: string, type: SlotType) => {
    const v = (values[name] ?? []).map((x) => x.trim()).filter(Boolean);
    if (!v.length) {
      ready = false;
      return '';
    }
    // Столбец без названия приходит ссылкой «#C» — в команде это буква.
    if (type === 'column' || type === 'columns') return v.map((c) => (/^#[A-Z]{1,3}$/.test(c) ? c.slice(1) : quoted(c))).join(', ');
    if (type === 'sheet' || type === 'file' || type === 'text') return quoted(v[0]);
    return v[0];
  });
  return ready ? text : null;
}
