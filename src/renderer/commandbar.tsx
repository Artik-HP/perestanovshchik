// Строка команд (Ctrl+K) и «Журнал команд».
import { forwardRef, useImperativeHandle, useMemo, useRef, useState } from 'react';
import { t } from '../core/i18n';
import type { CommandBy } from '../service/types';

const HISTORY_KEY = 'cmdHistory';
const loadHistory = (): string[] => {
  try {
    const v = JSON.parse(localStorage.getItem(HISTORY_KEY) ?? '[]');
    return Array.isArray(v) ? v.filter((x) => typeof x === 'string') : [];
  } catch {
    return [];
  }
};

export interface CommandBarHandle {
  focus(): void;
  /** Подставить текст (пример из справки) и поставить курсор в конец. */
  insert(text: string): void;
}

/** Последнее «слово» для подсказки: после пробела или открывающей кавычки «. */
function tokenAt(text: string): { start: number; token: string } {
  const q = text.lastIndexOf('«');
  if (q >= 0 && !text.slice(q).includes('»')) return { start: q, token: text.slice(q + 1) };
  const m = /(\S*)$/.exec(text)!;
  return { start: text.length - m[1].length, token: m[1] };
}

export const CommandBar = forwardRef<
  CommandBarHandle,
  {
    names: string[];
    /** Свои команды: подсказываются целой фразой. */
    phrases: string[];
    busy: boolean;
    /** Команда у ИИ — показать «Остановить». */
    aiRunning: boolean;
    aiEnabled: boolean;
    onStop: () => void;
    disabled: boolean;
    recording: number | null;
    onRun: (text: string) => Promise<boolean>;
    onStopRecording: () => void;
    onEscape: () => void;
    /** Кнопка «?»: открыть список всех встроенных команд. */
    onHelp: () => void;
    onTemplates: () => void;
    onPhrases: () => void;
  }
>(function CommandBar({ names, phrases, busy, aiRunning, aiEnabled, onStop, disabled, recording, onRun, onStopRecording, onEscape, onHelp, onTemplates, onPhrases }, ref) {
  const [text, setText] = useState('');
  const [hist, setHist] = useState<string[]>(loadHistory);
  const [pos, setPos] = useState<number | null>(null);
  const [pick, setPick] = useState(-1);
  const [open, setOpen] = useState(false);
  const input = useRef<HTMLInputElement>(null);
  useImperativeHandle(
    ref,
    () => ({
      focus: () => input.current?.focus(),
      insert: (v: string) => {
        setText(v);
        setPos(null);
        setOpen(false);
        setTimeout(() => {
          input.current?.focus();
          input.current?.setSelectionRange(v.length, v.length);
        });
      },
    }),
    [],
  );

  const suggestions = useMemo(() => {
    const { token } = tokenAt(text);
    if (!token) return [];
    const starts = (n: string, by: string) => n.toLowerCase().startsWith(by.toLowerCase()) && n.toLowerCase() !== by.toLowerCase();
    const whole = phrases.filter((p) => starts(p, text.trimStart()));
    return [...new Set([...whole, ...names.filter((n) => starts(n, token))])].slice(0, 8);
  }, [text, names, phrases]);
  const shown = open && suggestions.length > 0;

  const accept = (s: string) => {
    if (phrases.includes(s) && s.toLowerCase().startsWith(text.trimStart().toLowerCase())) {
      setText(s);
      setOpen(false);
      setPick(-1);
      input.current?.focus();
      return;
    }
    const { start } = tokenAt(text);
    const quoted = /\s/.test(s) ? `«${s}»` : s;
    setText(`${text.slice(0, start)}${quoted} `);
    setOpen(false);
    setPick(-1);
    input.current?.focus();
  };

  const run = async () => {
    const cmd = text.trim();
    if (!cmd || busy || disabled) return;
    const next = [cmd, ...hist.filter((h) => h !== cmd)].slice(0, 100);
    setHist(next);
    localStorage.setItem(HISTORY_KEY, JSON.stringify(next));
    setPos(null);
    setOpen(false);
    if (await onRun(cmd)) setText('');
  };

  return (
    <div className="command-bar">
      <div className="command-input">
        <input
          ref={input}
          data-testid="command-input"
          data-tip="cmdbar.input"
          aria-label={t('cmdbar.label')}
          placeholder={t(aiEnabled ? 'cmdbar.placeholderAi' : 'cmdbar.placeholder')}
          value={text}
          disabled={disabled}
          readOnly={busy}
          autoComplete="off"
          spellCheck={false}
          onChange={(e) => {
            setText(e.target.value);
            setOpen(true);
            setPick(-1);
            setPos(null);
          }}
          // Пока шла задержка, курсор мог вернуться в строку — тогда подсказки нужны.
          onBlur={() => setTimeout(() => document.activeElement !== input.current && setOpen(false), 150)}
          onKeyDown={(e) => {
            if (shown && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
              e.preventDefault();
              const d = e.key === 'ArrowDown' ? 1 : -1;
              setPick((p) => (p + d + suggestions.length) % suggestions.length);
              return;
            }
            if (shown && (e.key === 'Tab' || (e.key === 'Enter' && pick >= 0))) {
              e.preventDefault();
              accept(suggestions[Math.max(pick, 0)]);
              return;
            }
            if (e.key === 'Enter') {
              e.preventDefault();
              run();
              return;
            }
            if (e.key === 'Escape') {
              e.preventDefault();
              if (shown) setOpen(false);
              else onEscape();
              return;
            }
            // ↑/↓ — история команд.
            if (e.key === 'ArrowUp' && hist.length) {
              e.preventDefault();
              const p = pos === null ? 0 : Math.min(pos + 1, hist.length - 1);
              setPos(p);
              setText(hist[p]);
            } else if (e.key === 'ArrowDown' && pos !== null) {
              e.preventDefault();
              const p = pos - 1;
              setPos(p < 0 ? null : p);
              setText(p < 0 ? '' : hist[p]);
            }
          }}
        />
        {shown && (
          <ul className="suggestions" role="listbox" aria-label={t('cmdbar.suggestions')}>
            {suggestions.map((s, i) => (
              <li
                key={s}
                role="option"
                aria-selected={i === pick}
                className={i === pick ? 'current' : ''}
                onMouseDown={(e) => {
                  e.preventDefault();
                  accept(s);
                }}
              >
                {s}
              </li>
            ))}
          </ul>
        )}
      </div>
      <button type="button" className="help-dot" data-testid="command-help-button" data-tip="cmdbar.help" aria-label={t('cmdbar.helpLabel')} onClick={onHelp}>
        ?
      </button>
      <button type="button" data-testid="open-templates" data-tip="cmdbar.templates" disabled={disabled || busy} onClick={onTemplates}>
        {t('cmdbar.templates')}
      </button>
      <button type="button" data-testid="open-phrases" data-tip="cmdbar.phrases" disabled={busy} onClick={onPhrases}>
        {t('cmdbar.phrases')}
      </button>
      {busy ? (
        <>
          <span className="spinner" title={t(aiRunning ? 'cmdbar.busyAi' : 'cmdbar.busy')} aria-label={t(aiRunning ? 'cmdbar.busyAi' : 'cmdbar.busy')} />
          {aiRunning && (
            <button data-testid="command-stop" data-tip="cmdbar.stop" onClick={onStop}>
              {t('cmdbar.stop')}
            </button>
          )}
        </>
      ) : (
        <button className="primary" data-tip="cmdbar.run" onClick={run} disabled={disabled || !text.trim()}>
          {t('cmdbar.run')}
        </button>
      )}
      {recording !== null && (
        <span className="recording">
          {t('cmdbar.recording', { n: recording })}
          <button data-tip="cmdbar.stopRec" onClick={onStopRecording}>
            {t('cmdbar.stopRecording')}
          </button>
        </span>
      )}
    </div>
  );
});

export interface LogEntry {
  id: number;
  text: string;
  time: string;
  by: CommandBy;
  /** Для команд ИИ: модель и стоимость. */
  ai?: { model: string; cost?: number };
  ok: boolean;
  steps: string[];
  notes: string[];
  error?: string;
  docId: string;
  /** Номер записи в «Истории» файла — для кнопки «Отменить». */
  histIndex?: number;
  recipe?: { op: string; params: unknown; description: string }[];
  /** Фраза не понята: можно научить программу или подключить ИИ. */
  unknown?: boolean;
  /** Шаги уже сохранены под этой фразой. */
  learned?: boolean;
}

export function CommandLog({
  entries,
  canUndo,
  onUndo,
  onSaveRecipe,
  onLearn,
  onTeach,
  onConnect,
  onClose,
}: {
  entries: LogEntry[];
  canUndo: (e: LogEntry) => boolean;
  onUndo: (e: LogEntry) => void;
  onSaveRecipe: (e: LogEntry) => void;
  /** Команда ИИ удалась: запомнить фразу вместе с шагами. */
  onLearn: (e: LogEntry) => void;
  onTeach: (e: LogEntry) => void;
  /** Не задан — ИИ уже подключён. */
  onConnect?: () => void;
  onClose: () => void;
}) {
  return (
    <div className="command-log" data-testid="command-log">
      <div className="log-head">
        <span>{t('log.title')}</span>
        <button className="close" data-tip="log.close" onClick={onClose}>
          {t('dlg.removeMark')}
        </button>
      </div>
      {entries.length === 0 && <div className="log-empty">{t('log.empty')}</div>}
      {entries.map((e) => (
        <div key={e.id} className={`log-entry ${e.ok ? '' : 'failed'}`} data-testid="log-entry">
          <div className="log-line">
            <b>{e.text}</b>
            <span className="log-meta">
              {new Date(e.time).toLocaleTimeString('ru-RU')} · {e.by === 'ai' && e.ai ? t('log.by.aiModel', { model: e.ai.model }) : t(`log.by.${e.by}`)}
              {e.ai?.cost !== undefined && ` · ${t('log.cost', { cost: e.ai.cost < 0.01 ? e.ai.cost.toFixed(5) : e.ai.cost.toFixed(3) })}`}
            </span>
          </div>
          <div className="log-result">
            {e.ok ? t('log.done', { steps: e.steps.map((s, i) => (e.steps.length > 1 ? `${i + 1}) ${s}` : s)).join('; ') }) : e.error}
          </div>
          {e.notes.map((n, i) => (
            <div key={i} className="log-note">
              {n}
            </div>
          ))}
          {e.unknown && (
            <div className="log-actions">
              <button data-tip="log.teach" onClick={() => onTeach(e)}>
                {t('log.teach')}
              </button>
              {onConnect && (
                <button data-tip="log.connect" onClick={onConnect}>
                  {t('log.connect')}
                </button>
              )}
            </div>
          )}
          {e.ok && e.histIndex !== undefined && (
            <div className="log-actions">
              <button
                disabled={!canUndo(e)}
                title={canUndo(e) ? undefined : t('log.undoHint')}
                data-tip={canUndo(e) ? 'log.undo' : undefined}
                onClick={() => onUndo(e)}
              >
                {t('log.undo')}
              </button>
              {e.recipe && e.recipe.length > 0 && (
                <button data-tip="log.saveRecipe" onClick={() => onSaveRecipe(e)}>
                  {t('log.saveRecipe')}
                </button>
              )}
              {e.by === 'ai' && !e.learned && e.recipe && e.recipe.length > 0 && (
                <button data-testid="log-learn" data-tip="log.learn" onClick={() => onLearn(e)}>
                  {t('log.learn')}
                </button>
              )}
            </div>
          )}
        </div>
      ))}
    </div>
  );
}
