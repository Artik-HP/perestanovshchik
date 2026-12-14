// Небольшие компоненты интерфейса. Все надписи — через t() из ru.json.
import { useEffect, useRef, useState, type ReactNode } from 'react';
import { t } from '../core/i18n';
import type { CellInfo, DocInfo, HistoryItem, Stats } from '../service/types';
import { MENU, MOUSE_ACTIONS, keyLabel, keyOf } from '../shared/commands';
import { plural } from './actions';

// ───────── диалог ─────────

export interface DialogButton {
  label: string;
  value: string;
  primary?: boolean;
}

export interface DialogSpec {
  title: string;
  message?: string;
  list?: string[];
  body?: ReactNode;
  buttons: DialogButton[];
  checkbox?: string;
  /** Значение кнопки для Escape / клика мимо. */
  cancel: string;
}

export function Dialog({ spec, onClose }: { spec: DialogSpec; onClose: (value: string, checked: boolean) => void }) {
  const [checked, setChecked] = useState(false);
  const first = useRef<HTMLButtonElement>(null);
  useEffect(() => first.current?.focus(), []);
  return (
    <div
      className="backdrop"
      onMouseDown={(e) => e.target === e.currentTarget && onClose(spec.cancel, checked)}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.stopPropagation();
          onClose(spec.cancel, checked);
        }
      }}
    >
      <div className="dialog" role="dialog" aria-modal="true" aria-label={spec.title} data-testid="dialog">
        <h2>{spec.title}</h2>
        {spec.message && <p>{spec.message}</p>}
        {spec.list && (
          <ul>
            {spec.list.map((x, i) => (
              <li key={i}>{x}</li>
            ))}
          </ul>
        )}
        {spec.body}
        {spec.checkbox && (
          <label>
            <input type="checkbox" checked={checked} onChange={(e) => setChecked(e.target.checked)} />
            {spec.checkbox}
          </label>
        )}
        <div className="buttons">
          {spec.buttons.map((b, i) => (
            <button
              key={b.value}
              ref={i === 0 ? first : undefined}
              className={b.primary ? 'primary' : 'bordered'}
              onClick={() => onClose(b.value, checked)}
            >
              {b.label}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}

export function ShortcutsBody() {
  return (
    <div className="scroll">
      <table>
        <tbody>
          {MENU.flatMap((m) =>
            m.items
              .filter((it): it is { cmd: string; key: string } => it !== '-' && !!it.key)
              .map((it) => (
                <tr key={it.cmd}>
                  <td className="key">{keyLabel(it.key)}</td>
                  <td>{t(`cmd.${it.cmd}`)}</td>
                </tr>
              )),
          )}
          {MOUSE_ACTIONS.map((k) => (
            <tr key={k}>
              <td className="key">{t(`${k}.key`)}</td>
              <td>{t(k)}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

// ───────── контекстное меню ─────────

export interface MenuItem {
  cmd: string;
  disabled?: boolean;
}

export function ContextMenu({
  x,
  y,
  items,
  onPick,
  onClose,
}: {
  x: number;
  y: number;
  items: (MenuItem | '-')[];
  onPick: (cmd: string) => void;
  onClose: () => void;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState({ x, y });
  useEffect(() => {
    const el = ref.current!;
    const r = el.getBoundingClientRect();
    setPos({ x: Math.max(4,Math.min(x, window.innerWidth - r.width - 4)), y: Math.max(4, Math.min(y, window.innerHeight - r.height - 4)) });
    el.querySelector('button')?.focus();
    const close = (e: MouseEvent) => !el.contains(e.target as Node) && onClose();
    const esc = (e: KeyboardEvent) => e.key === 'Escape' && onClose();
    // React 18 выполняет этот эффект синхронно внутри того же mousedown, что открыл меню.
    // Подписываемся на следующем такте, иначе это же событие сразу закроет меню.
    const timer = setTimeout(() => window.addEventListener('mousedown', close));
    window.addEventListener('keydown', esc);
    return () => {
      clearTimeout(timer);
      window.removeEventListener('mousedown', close);
      window.removeEventListener('keydown', esc);
    };
  }, [x, y, onClose]);
  return (
    <div className="context-menu" ref={ref} style={{ left: pos.x, top: pos.y }} role="menu" data-testid="context-menu">
      {items.map((it, i) =>
        it === '-' ? (
          <hr key={i} />
        ) : (
          <button
            key={it.cmd}
            role="menuitem"
            disabled={it.disabled}
            onClick={() => onPick(it.cmd)}
            data-tip={`cmd.${it.cmd}`}
            data-tip-key={keyOf(it.cmd) ? keyLabel(keyOf(it.cmd)!) : undefined}
          >
            <span>{t(`cmd.${it.cmd}`)}</span>
            {keyOf(it.cmd) && <span className="key">{keyLabel(keyOf(it.cmd)!)}</span>}
          </button>
        ),
      )}
    </div>
  );
}

// ───────── панель инструментов ─────────

export const TOOLBAR: (string | '-')[] = [
  'open',
  'save',
  '-',
  'undo',
  'redo',
  '-',
  'cut',
  'copy',
  'paste',
  '-',
  'rowsUp',
  'rowsDown',
  'colsLeft',
  'colsRight',
  'toStart',
  'toEnd',
  'swap',
  '-',
  'dataMenu',
  'splitView',
  'recipes',
  'toggleHistory',
  'theme',
  'shortcuts',
];

export function Toolbar({
  enabled,
  onCmd,
  onDataMenu,
}: {
  enabled: Record<string, boolean>;
  onCmd: (cmd: string) => void;
  /** Кнопка «Данные»: открыть список команд перемещения под кнопкой (x, y — левый нижний угол). */
  onDataMenu: (x: number, y: number) => void;
}) {
  return (
    <div className="toolbar" role="toolbar">
      {TOOLBAR.map((cmd, i) =>
        cmd === '-' ? (
          <span key={i} className="sep" />
        ) : cmd === 'dataMenu' ? (
          <button
            key={cmd}
            type="button"
            data-cmd={cmd}
            data-testid="data-menu"
            data-tip="cmd.dataMenu"
            aria-haspopup="menu"
            onClick={(e) => {
              const r = e.currentTarget.getBoundingClientRect();
              onDataMenu(r.left, r.bottom + 2);
            }}
          >
            {t('tool.dataMenu')}
          </button>
        ) : (
          <button
            key={cmd}
            disabled={enabled[cmd] === false}
            onClick={() => onCmd(cmd)}
            // Карточка-подсказка: что делает кнопка, как ею пользоваться и какая у неё горячая клавиша.
            data-tip={`cmd.${cmd}`}
            data-tip-key={keyOf(cmd) ? keyLabel(keyOf(cmd)!) : undefined}
            data-cmd={cmd}
          >
            {t(`tool.${cmd}`)}
          </button>
        ),
      )}
    </div>
  );
}

// ───────── вкладки ─────────

export function DocTabs({
  docs,
  active,
  onPick,
  onClose,
}: {
  docs: DocInfo[];
  active: string | null;
  onPick: (id: string) => void;
  onClose: (id: string) => void;
}) {
  if (docs.length === 0) return null;
  return (
    <div className="tabs" role="tablist">
      {docs.map((d) => (
        <div key={d.docId} role="tab" aria-selected={d.docId === active} className={`tab ${d.docId === active ? 'active' : ''}`} onClick={() => onPick(d.docId)} title={d.path}>
          {d.dirty ? '● ' : ''}
          {d.name}
          <button
            className="close"
            data-tip="doc.close"
            onClick={(e) => {
              e.stopPropagation();
              onClose(d.docId);
            }}
          >
            ×
          </button>
        </div>
      ))}
    </div>
  );
}

export function SheetTabs({
  doc,
  sheet,
  onPick,
  onMove,
}: {
  doc: DocInfo;
  sheet: number;
  onPick: (id: number) => void;
  onMove: (name: string, position: number) => void;
}) {
  const [dragging, setDragging] = useState<number | null>(null);
  const [over, setOver] = useState<number | null>(null);
  return (
    <div className="tabs sheet-tabs" role="tablist" data-tip="sheetTabs">
      {doc.sheets.map((s, i) => (
        <div
          key={s.id}
          role="tab"
          aria-selected={s.id === sheet}
          className={`tab ${s.id === sheet ? 'active' : ''} ${over === i && dragging !== null ? 'drop-target' : ''}`}
          draggable
          onDragStart={() => setDragging(i)}
          onDragOver={(e) => {
            e.preventDefault();
            setOver(i);
          }}
          onDragEnd={() => {
            setDragging(null);
            setOver(null);
          }}
          onDrop={(e) => {
            e.preventDefault();
            if (dragging !== null && dragging !== i) onMove(doc.sheets[dragging].name, i + 1);
            setDragging(null);
            setOver(null);
          }}
          onClick={() => onPick(s.id)}
        >
          {s.name}
        </div>
      ))}
    </div>
  );
}

// ───────── строка формул ─────────

export function FormulaBar({ info }: { info: CellInfo | null }) {
  return (
    <div className="formula-bar">
      <div className="addr" data-testid="address" data-tip="formula.addr">
        {info?.address ?? ''}
      </div>
      <div className="fx" data-tip="formula.fx">
        {t('formulaBar.fx')}
      </div>
      <div className="text" data-testid="formula" title={info?.text}>
        {info?.text ?? ''}
      </div>
    </div>
  );
}

// ───────── строка состояния ─────────

export function StatusBar({
  stats,
  message,
  kind,
  zoom,
  onZoom,
}: {
  stats: Stats | null;
  message: string;
  kind: 'info' | 'hint' | 'error';
  zoom: number;
  onZoom: (z: number) => void;
}) {
  let sel = '';
  if (stats && stats.cells > 1) {
    sel =
      stats.rows > 1
        ? t('status.selectedRows', { n: stats.rows, word: plural(stats.rows, 'word.rows') })
        : t('status.selectedCells', { n: stats.cells, word: plural(stats.cells, 'word.cells') });
    if (stats.sum !== undefined) sel += t('status.sumAvg', { sum: stats.sum, avg: stats.avg! });
  }
  return (
    <div className="status" role="status">
      <span className={`msg ${kind}`} data-testid="status-msg" data-tip="status.msg">
        {message}
      </span>
      <span data-testid="status-sel" data-tip={sel ? 'status.sel' : undefined}>
        {sel}
      </span>
      <input
        type="range"
        min={50}
        max={200}
        step={10}
        value={Math.round(zoom * 100)}
        onChange={(e) => onZoom(Number(e.target.value) / 100)}
        data-tip="status.zoom"
        aria-label={t('tip.zoom')}
      />
      <span data-tip="status.zoom">{t('status.zoom', { n: Math.round(zoom * 100) })}</span>
    </div>
  );
}

// ───────── «История» ─────────

export function HistoryPanel({
  items,
  undone,
  onPick,
  onClose,
}: {
  items: HistoryItem[];
  undone: number;
  onPick: (index: number) => void;
  onClose: () => void;
}) {
  const done = items.length - undone;
  return (
    <aside className="side-panel" data-testid="history">
      <h3>
        {t('history.title')}
        <button onClick={onClose} data-tip="history.close">
          ×
        </button>
      </h3>
      <ol>
        <li className={done === 0 ? 'current' : ''} onClick={() => onPick(-1)}>
          {t('history.initial')}
        </li>
        {items.map((it, i) => (
          <li key={i} className={`${i >= done ? 'undone' : ''} ${i === done - 1 ? 'current' : ''}`} onClick={() => onPick(i)} data-tip="history.item">
            <span className="time">{new Date(it.time).toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' })}</span>
            {it.label || it.steps[0]}
            {it.steps.map((s, j) => (
              <div key={j} className="step">
                {s}
              </div>
            ))}
          </li>
        ))}
      </ol>
    </aside>
  );
}
