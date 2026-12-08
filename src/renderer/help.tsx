// Встроенная справка (F1): показывает ИНСТРУКЦИЯ.md из корня проекта (встраивается при сборке),
// поэтому справка и инструкция не расходятся. Свой маленький разбор Markdown: заголовки, абзацы,
// списки, таблицы, цитаты, код и **жирный**/`код`/[ссылки] внутри строк. HTML из текста не вставляется.
import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { t } from '../core/i18n';
import manual from '../../ИНСТРУКЦИЯ.md?raw'; // i18n-ok: имя файла

type Block =
  | { kind: 'h'; level: number; text: string; id: string }
  | { kind: 'p'; text: string }
  | { kind: 'ul' | 'ol'; items: string[] }
  | { kind: 'table'; rows: string[][] }
  | { kind: 'quote'; text: string }
  | { kind: 'code'; text: string };

export interface HelpSection {
  id: string;
  title: string;
  blocks: Block[];
  /** Весь текст раздела в нижнем регистре — для поиска. */
  plain: string;
}

const slug = (s: string, i: number) => `h${i}-${s.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '-')}`;

export function parseMarkdown(md: string): Block[] {
  const lines = md.replace(/\r\n/g, '\n').split('\n');
  const out: Block[] = [];
  let i = 0;
  let hn = 0;
  while (i < lines.length) {
    const line = lines[i];
    if (!line.trim()) {
      i++;
      continue;
    }
    if (line.startsWith('```')) {
      const body: string[] = [];
      for (i++; i < lines.length && !lines[i].startsWith('```'); i++) body.push(lines[i]);
      i++;
      out.push({ kind: 'code', text: body.join('\n') });
      continue;
    }
    const h = /^(#{1,4})\s+(.*)$/.exec(line);
    if (h) {
      out.push({ kind: 'h', level: h[1].length, text: h[2].trim(), id: slug(h[2], hn++) });
      i++;
      continue;
    }
    if (line.startsWith('|')) {
      const rows: string[][] = [];
      for (; i < lines.length && lines[i].startsWith('|'); i++) {
        const cells = lines[i].trim().replace(/^\||\|$/g, '').split('|').map((c) => c.trim());
        if (cells.every((c) => /^:?-{3,}:?$/.test(c))) continue; // строка-разделитель
        rows.push(cells);
      }
      out.push({ kind: 'table', rows });
      continue;
    }
    if (line.startsWith('>')) {
      const body: string[] = [];
      for (; i < lines.length && lines[i].startsWith('>'); i++) body.push(lines[i].replace(/^>\s?/, ''));
      out.push({ kind: 'quote', text: body.join(' ') });
      continue;
    }
    const li = /^\s*([-*]|\d+\.)\s+(.*)$/.exec(line);
    if (li) {
      const ordered = /\d/.test(li[1]);
      const items: string[] = [];
      for (; i < lines.length; i++) {
        const m = /^\s*([-*]|\d+\.)\s+(.*)$/.exec(lines[i]);
        if (m) items.push(m[2]);
        else if (lines[i].trim() && /^\s{2,}/.test(lines[i]) && items.length) items[items.length - 1] += ` ${lines[i].trim()}`;
        else break;
      }
      out.push({ kind: ordered ? 'ol' : 'ul', items });
      continue;
    }
    const body: string[] = [];
    for (; i < lines.length && lines[i].trim() && !/^(#{1,4}\s|\||>|```|\s*([-*]|\d+\.)\s)/.test(lines[i]); i++) body.push(lines[i].trim());
    // Переносы строк внутри абзаца сохраняются: «Результат: …» в шагах идёт с новой строки.
    out.push({ kind: 'p', text: body.join('\n') });
  }
  return out;
}

/** Разделы по заголовкам второго уровня; всё до первого такого заголовка — вступление. */
export function helpSections(md: string): HelpSection[] {
  const sections: HelpSection[] = [];
  let cur: HelpSection | null = null;
  for (const b of parseMarkdown(md)) {
    if (b.kind === 'h' && b.level <= 2) {
      cur = { id: b.id, title: b.text, blocks: [], plain: '' };
      sections.push(cur);
      continue; // заголовок раздела показывается отдельно, над его текстом
    }
    if (!cur) {
      cur = { id: 'intro', title: '', blocks: [], plain: '' };
      sections.push(cur);
    }
    cur.blocks.push(b);
  }
  for (const s of sections) s.plain = `${s.title}\n${JSON.stringify(s.blocks)}`.toLowerCase();
  return sections;
}

/** Найденное слово подсвечивается (без учёта регистра). */
function mark(text: string, q: string, key: number): ReactNode {
  if (!q) return text;
  const lower = text.toLowerCase();
  const out: ReactNode[] = [];
  let from = 0;
  for (let i = lower.indexOf(q); i >= 0; i = lower.indexOf(q, from)) {
    if (i > from) out.push(text.slice(from, i));
    out.push(<mark key={i}>{text.slice(i, i + q.length)}</mark>);
    from = i + q.length;
  }
  if (from === 0) return text;
  if (from < text.length) out.push(text.slice(from));
  return <span key={key}>{out}</span>;
}

/** **жирный**, `код`, [текст](адрес) — без вставки HTML. */
function inline(text: string, q = ''): ReactNode[] {
  const out: ReactNode[] = [];
  const re = /\*\*(.+?)\*\*|`([^`]+)`|\[([^\]]+)\]\(([^)]+)\)/g;
  let last = 0;
  let m: RegExpExecArray | null;
  let k = 0;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(mark(text.slice(last, m.index), q, k++));
    if (m[1] !== undefined) out.push(<b key={k++}>{mark(m[1], q, 0)}</b>);
    else if (m[2] !== undefined) out.push(<code key={k++}>{mark(m[2], q, 0)}</code>);
    else
      out.push(
        <span key={k++} className="link" title={m[4]}>
          {mark(m[3], q, 0)}
          {/^https?:/.test(m[4]) && m[4] !== m[3] ? ` (${m[4]})` : ''}
        </span>,
      );
    last = re.lastIndex;
  }
  if (last < text.length) out.push(mark(text.slice(last), q, k++));
  return out;
}

function renderBlock(b: Block, key: number, q: string): ReactNode {
  switch (b.kind) {
    case 'h': {
      const Tag = (`h${Math.min(b.level + 1, 5)}` as 'h3');
      return (
        <Tag key={key} id={b.id}>
          {inline(b.text, q)}
        </Tag>
      );
    }
    case 'p':
      return <p key={key}>{inline(b.text, q)}</p>;
    case 'ul':
    case 'ol': {
      const Tag = b.kind;
      return (
        <Tag key={key}>
          {b.items.map((it, i) => (
            <li key={i}>{inline(it, q)}</li>
          ))}
        </Tag>
      );
    }
    case 'table':
      return (
        <table key={key}>
          <tbody>
            {b.rows.map((r, i) => (
              <tr key={i}>{r.map((c, j) => (i === 0 ? <th key={j}>{inline(c, q)}</th> : <td key={j}>{inline(c, q)}</td>))}</tr>
            ))}
          </tbody>
        </table>
      );
    case 'quote':
      return <blockquote key={key}>{inline(b.text, q)}</blockquote>;
    case 'code':
      return <pre key={key}>{mark(b.text, q, 0)}</pre>;
  }
}

export function HelpDialog({ onClose }: { onClose: () => void }) {
  const sections = useMemo(() => helpSections(manual), []);
  const [query, setQuery] = useState('');
  const [current, setCurrent] = useState(sections.find((s) => s.title)?.id ?? sections[0]?.id);
  const body = useRef<HTMLDivElement>(null);
  const search = useRef<HTMLInputElement>(null);
  const q = query.trim().toLowerCase();
  const found = q ? sections.filter((s) => s.plain.includes(q)) : sections;
  const shown = q ? found : sections.filter((s) => s.id === current);

  // Тела эффектов — в фигурных скобках: в новом Chromium scrollTo() возвращает Promise,
  // а React принял бы его за функцию очистки и упал.
  useEffect(() => {
    search.current?.focus();
  }, []);
  // При поиске — прокрутка к первому совпадению, иначе — к началу раздела.
  useEffect(() => {
    const first = q ? body.current?.querySelector('mark') : null;
    if (first) first.scrollIntoView({ block: 'center' });
    else body.current?.scrollTo(0, 0);
  }, [current, q]);

  return (
    <div className="backdrop" onMouseDown={(e) => e.target === e.currentTarget && onClose()}>
      <div
        className="dialog help-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('dlg.help.title')}
        data-testid="help"
        onKeyDown={(e) => {
          if (e.key === 'Escape') {
            e.stopPropagation();
            onClose();
          }
        }}
      >
        <div className="help-head">
          <h2>{t('dlg.help.title')}</h2>
          <input
            ref={search}
            type="search"
            placeholder={t('help.search')}
            aria-label={t('help.search')}
            data-testid="help-search"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
          <button type="button" className="primary" onClick={onClose} data-testid="ok">
            {t('dlg.close')}
          </button>
        </div>
        <div className="help-main">
          <nav className="help-toc" aria-label={t('help.contents')}>
            {(q ? found : sections)
              .filter((s) => s.title)
              .map((s) => (
                <button
                  type="button"
                  key={s.id}
                  className={s.id === current && !q ? 'current' : ''}
                  onClick={() => {
                    setQuery('');
                    setCurrent(s.id);
                  }}
                >
                  {s.title}
                </button>
              ))}
          </nav>
          <div className="help-body" ref={body} data-testid="help-body">
            {q && found.length === 0 && <p>{t('help.notFound')}</p>}
            {shown.map((s) => (
              <section key={s.id}>
                {s.title && <h2>{inline(s.title, q)}</h2>}
                {s.blocks.map((b, i) => renderBlock(b, i, q))}
              </section>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}
