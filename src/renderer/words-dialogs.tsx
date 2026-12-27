// Окна «своих слов»: заготовки команд, мои слова и команды, подключение ИИ (ключ OpenRouter).
import { useMemo, useState } from 'react';
import { t } from '../core/i18n';
import { TEMPLATE_GROUPS, fillTemplate, templateDefaults, templates, type Slot, type Template, type TemplateEnv } from '../core/templates';
import type { PhraseDTO } from '../service/types';
import type { AiSettingsView } from '../shared/ai';
import { Modal } from './dialogs';
import { core } from './rpc';

type Explain = (text: string) => Promise<{ ok: boolean; text: string }>;
type Note = { ok: boolean; text: string } | null;

/** Сообщение ошибки без служебной приставки Electron. */
const messageOf = (e: unknown) => (e instanceof Error ? e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, '') : String(e));

function NoteLine({ note, mark }: { note: Note; mark: string }) {
  return note && note.text ? (
    <p className={note.ok ? 'note-line' : 'note-line error'} data-testid={mark} role="status">
      {note.text}
    </p>
  ) : null;
}

// ───────── Заготовки ─────────

export type TemplateResult = { action: 'run' | 'insert' | 'name'; text: string };

export function TemplatesDialog({ start, env, explain, onDone }: { /** Заготовка, открытая сразу (пункт меню «Таблица»). */ start?: string; env: TemplateEnv; explain: Explain; onDone: (r: TemplateResult | null) => void }) {
  const all = useMemo(() => templates(), []);
  const first = all.find((x) => x.id === start) ?? all[0];
  const [current, setCurrent] = useState<Template>(first);
  const [values, setValues] = useState(() => templateDefaults(first, env));
  const [filter, setFilter] = useState('');
  const [note, setNote] = useState<Note>(null);
  const q = filter.trim().toLowerCase();
  const shown = q ? all.filter((x) => `${x.title} ${t(`tpl.${x.group}.title`)} ${x.command}`.toLowerCase().includes(q)) : all;
  const text = fillTemplate(current, values);
  const noFiles = current.slots.some((s) => s.type === 'file') && env.files.length === 0;

  const pick = (x: Template) => {
    setCurrent(x);
    setValues(templateDefaults(x, env));
    setNote(null);
  };
  const set = (name: string, v: string[]) => {
    setValues((p) => ({ ...p, [name]: v }));
    setNote(null);
  };

  return (
    <Modal
      title={t('dlg.templates.title')}
      testId="templates"
      okLabel={t('dlg.templates.run')}
      okDisabled={!text}
      onOk={() => text && onDone({ action: 'run', text })}
      onCancel={() => onDone(null)}
    >
      <div className="words-dialog">
        <p className="hint">{t('dlg.templates.text')}</p>
        <div className="template-body">
          <div className="template-list">
            <input
              type="search"
              data-testid="template-search"
              placeholder={t('dlg.templates.search')}
              aria-label={t('dlg.templates.search')}
              value={filter}
              onChange={(e) => setFilter(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && e.preventDefault()}
            />
            <div className="template-scroll">
              {shown.length === 0 && <p className="hint">{t('dlg.templates.nothing')}</p>}
              {TEMPLATE_GROUPS.map((g) => {
                const items = shown.filter((x) => x.group === g);
                return items.length ? (
                  <section key={g}>
                    <h4>{t(`tpl.${g}.title`)}</h4>
                    {items.map((x) => (
                      <button key={x.id} type="button" data-testid="template" ref={(el) => { if (start && x.id === start && x.id === current.id) el?.scrollIntoView({ block: 'nearest' }); }} className={x.id === current.id ? 'current' : ''} aria-pressed={x.id === current.id} onClick={() => pick(x)}>
                        {x.title}
                      </button>
                    ))}
                  </section>
                ) : null;
              })}
            </div>
          </div>
          <div className="template-form" data-testid="template-form">
            <h3>{current.title}</h3>
            {current.slots.map((s) => (
              <label key={`${current.id}-${s.name}`} className="form-row">
                <span className="form-label">{s.name}</span>
                <SlotField slot={s} env={env} value={values[s.name] ?? []} onChange={(v) => set(s.name, v)} />
              </label>
            ))}
            {noFiles && <p className="note-line error">{t('dlg.templates.noFiles')}</p>}
            <p className="template-preview">
              <span className="hint">{t('dlg.templates.preview')}</span> <b data-testid="template-command">{text ?? t('dlg.templates.incomplete')}</b>
            </p>
            <div className="form-row">
              <button type="button" className="bordered" disabled={!text} onClick={async () => text && setNote(await explain(text).catch((e) => ({ ok: false, text: messageOf(e) })))}>
                {t('dlg.templates.check')}
              </button>
              <button type="button" className="bordered" disabled={!text} onClick={() => text && onDone({ action: 'insert', text })}>
                {t('dlg.templates.insert')}
              </button>
              <button type="button" className="bordered" disabled={!text} onClick={() => text && onDone({ action: 'name', text })}>
                {t('dlg.templates.name')}
              </button>
            </div>
            <NoteLine note={note} mark="template-note" />
          </div>
        </div>
      </div>
    </Modal>
  );
}

function SlotField({ slot, env, value, onChange }: { slot: Slot; env: TemplateEnv; value: string[]; onChange: (v: string[]) => void }) {
  const label = (c: string) => (c.startsWith('#') ? c.slice(1) : c);
  const one = value[0] ?? '';
  const options = slot.type === 'choice' ? slot.options : slot.type === 'file' ? env.files : slot.type === 'column' || slot.type === 'columns' ? env.columns : null;
  if (slot.type === 'columns') {
    return (
      <select multiple size={Math.min(Math.max(env.columns.length, 3), 7)} value={value} onChange={(e) => onChange([...e.target.selectedOptions].map((o) => o.value))}>
        {env.columns.map((c) => (
          <option key={c} value={c}>
            {label(c)}
          </option>
        ))}
      </select>
    );
  }
  if (options) {
    return (
      <select value={one} onChange={(e) => onChange([e.target.value])}>
        {options.map((o) => (
          <option key={o} value={o}>
            {label(o)}
          </option>
        ))}
      </select>
    );
  }
  return (
    <>
      <input type={slot.type === 'number' ? 'number' : 'text'} min={0} list={slot.type === 'sheet' ? 'template-sheets' : undefined} value={one} onChange={(e) => onChange([e.target.value])} />
      {slot.type === 'sheet' && (
        <datalist id="template-sheets">
          {env.sheets.map((s) => (
            <option key={s} value={s} />
          ))}
        </datalist>
      )}
    </>
  );
}

// ───────── Мои слова и команды ─────────

export type PhraseDraft = Pick<PhraseDTO, 'phrase' | 'kind' | 'command'> & { steps?: PhraseDTO['steps'] };
const EMPTY: PhraseDraft = { phrase: '', kind: 'command', command: '' };

export function PhrasesDialog({
  initial,
  problem,
  draft: start,
  canPick,
  explain,
  onDone,
}: {
  initial: PhraseDTO[];
  /** Файл со словами не прочитан — показываем почему. */
  problem: string;
  draft?: PhraseDraft;
  /** Открыт файл: можно выбирать из заготовок и проверять. */
  canPick: boolean;
  explain: Explain;
  onDone: (r: 'templates' | null) => void;
}) {
  const [list, setList] = useState(initial);
  const [draft, setDraft] = useState<PhraseDraft>(start ?? EMPTY);
  /** Изменяемая фраза (её прежнее написание); null — новая. */
  const [editing, setEditing] = useState<string | null>(null);
  const [note, setNote] = useState<Note>(problem ? { ok: false, text: problem } : null);
  const act = (f: () => Promise<Note>) => f().then(setNote, (e) => setNote({ ok: false, text: messageOf(e) }));
  const ready = !!draft.phrase.trim() && !!(draft.command.trim() || draft.steps?.length);

  const save = () =>
    act(async () => {
      setList(await core.savePhrase(draft, editing ?? undefined));
      setDraft(EMPTY);
      setEditing(null);
      return { ok: true, text: t('status.phraseSaved', { name: draft.phrase.trim() }) };
    });

  return (
    <Modal title={t('dlg.phrases.title')} testId="phrases" okLabel={t('dlg.close')} onOk={() => onDone(null)} onCancel={() => onDone(null)} noCancel>
      <div className="words-dialog">
        <p className="hint">{t('dlg.phrases.text')}</p>
        <ul className="phrase-list">
          {list.length === 0 && !problem && <li className="hint">{t('dlg.phrases.empty')}</li>}
          {list.map((p) => (
            <li key={p.phrase} data-testid="phrase">
              <span className="phrase-text">
                <b>{p.phrase}</b> <span>{p.steps?.length ? t('dlg.phrases.learned', { steps: p.steps.map((s) => s.description).join('; ') }) : p.command}</span>
              </span>
              <button
                type="button"
                className="bordered"
                onClick={() => {
                  setDraft({ phrase: p.phrase, kind: p.kind, command: p.command, steps: p.steps });
                  setEditing(p.phrase);
                  setNote(null);
                }}
              >
                {t('dlg.phrases.edit')}
              </button>
              <button
                type="button"
                className="bordered"
                onClick={() =>
                  act(async () => {
                    setList(await core.deletePhrase(p.phrase));
                    if (editing === p.phrase) {
                      setEditing(null);
                      setDraft(EMPTY);
                    }
                    return { ok: true, text: t('phrase.forgotten', { name: p.phrase }) };
                  })
                }
              >
                {t('dlg.phrases.delete')}
              </button>
            </li>
          ))}
        </ul>
        <fieldset
          onKeyDown={(e) => {
            // Enter в полях запоминает фразу, а не закрывает окно.
            if (e.key !== 'Enter' || (e.target as HTMLElement).tagName !== 'INPUT') return;
            e.preventDefault();
            if (ready) save();
          }}
        >
          <label className="form-row">
            <span className="form-label">{t('dlg.phrases.kind')}</span>
            <select data-testid="phrase-kind" value={draft.kind} disabled={!!draft.steps?.length} onChange={(e) => setDraft({ ...draft, kind: e.target.value as PhraseDraft['kind'] })}>
              <option value="command">{t('dlg.phrases.kind.command')}</option>
              <option value="word">{t('dlg.phrases.kind.word')}</option>
            </select>
          </label>
          <label className="form-row">
            <span className="form-label">{t('dlg.phrases.phrase')}</span>
            <input data-testid="phrase-text" value={draft.phrase} placeholder={t('dlg.phrases.phrasePlaceholder')} onChange={(e) => setDraft({ ...draft, phrase: e.target.value })} />
          </label>
          {draft.steps?.length ? (
            <p className="hint">{t('dlg.phrases.learned', { steps: draft.steps.map((s) => s.description).join('; ') })}</p>
          ) : (
            <label className="form-row">
              <span className="form-label">{t('dlg.phrases.command')}</span>
              <input data-testid="phrase-command" value={draft.command} placeholder={t('dlg.phrases.commandPlaceholder')} onChange={(e) => setDraft({ ...draft, command: e.target.value })} />
            </label>
          )}
          {draft.kind === 'command' && !draft.steps?.length && <p className="hint">{t('dlg.phrases.slotsHint')}</p>}
          <div className="form-row">
            <button type="button" className="primary" data-testid="phrase-save" disabled={!ready} onClick={save}>
              {t('dlg.phrases.save')}
            </button>
            {draft.kind === 'command' && !draft.steps?.length && (
              <button type="button" className="bordered" data-testid="phrase-check" disabled={!canPick || !draft.command.trim()} onClick={() => act(() => explain(draft.command))}>
                {t('dlg.phrases.check')}
              </button>
            )}
            <button type="button" className="bordered" disabled={!canPick} onClick={() => onDone('templates')}>
              {t('dlg.phrases.fromTemplate')}
            </button>
          </div>
          <NoteLine note={note} mark="phrase-note" />
        </fieldset>
      </div>
    </Modal>
  );
}

// ───────── Подключить ИИ ─────────

export type ConnectReason = { kind: 'command'; text: string } | { kind: 'key' } | { kind: 'menu' };

/** Ключ проверяется и сохраняется главным процессом; окно его не хранит и прочитать обратно не может. */
export function AiConnectDialog({
  view,
  reason,
  onDone,
}: {
  view: AiSettingsView;
  reason: ConnectReason;
  onDone: (r: { view?: AiSettingsView; message?: string; never?: boolean } | null) => void;
}) {
  const [key, setKey] = useState('');
  const [never, setNever] = useState(false);
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState<Note>(null);
  // Отклонённый ключ повторно не предлагаем — нужен новый.
  const reuse = view.hasKey && reason.kind !== 'key';

  const connect = async () => {
    setBusy(true);
    setNote({ ok: true, text: t('dlg.connect.checking') });
    try {
      const r = await window.api.ai.connect(key.trim() || null);
      if (r.ok) return onDone({ view: r.view, message: r.message });
      setNote({ ok: false, text: r.message });
    } catch (e) {
      setNote({ ok: false, text: messageOf(e) });
    }
    setBusy(false);
  };

  return (
    <Modal
      title={t('dlg.connect.title')}
      testId="ai-connect"
      okLabel={t('dlg.connect.ok')}
      okDisabled={busy || !(key.trim() || reuse)}
      onOk={connect}
      onCancel={() => onDone(never ? { never } : null)}
      cancelLabel={t('dlg.connect.later')}
    >
      <div className="connect-dialog">
        <p>{reason.kind === 'command' ? t('dlg.connect.why', { text: reason.text }) : t(reason.kind === 'key' ? 'dlg.connect.whyKey' : 'dlg.connect.whyMenu')}</p>
        <div className="form-row">
          <span className="connect-step">{t('dlg.connect.step1')}</span>
          <button type="button" className="bordered" onClick={() => window.api.ai.openKeysPage()}>
            {t('dlg.connect.open')}
          </button>
        </div>
        <p>{t('dlg.connect.step2')}</p>
        <p>{t('dlg.connect.step3')}</p>
        <input
          type="password"
          className="wide"
          data-testid="connect-key"
          aria-label={t('dlg.connect.key')}
          autoComplete="off"
          spellCheck={false}
          placeholder={t(reuse ? 'dlg.connect.hasKey' : 'ai.settings.keyPlaceholder')}
          value={key}
          disabled={busy || view.keyFromEnv}
          onChange={(e) => setKey(e.target.value)}
        />
        <NoteLine note={note} mark="connect-status" />
        <p className="hint">{t('dlg.connect.storage')}</p>
        <p className="hint">{t('dlg.connect.models', { model: view.model, strong: view.strongModel })}</p>
        <div className="consent-text">
          <b>{t('dlg.connect.dataTitle')}</b>
          <p>{t('ai.consent.text')}</p>
        </div>
        {reason.kind === 'command' && (
          <label className="form-row">
            <input type="checkbox" data-testid="connect-never" checked={never} onChange={(e) => setNever(e.target.checked)} />
            {t('dlg.connect.never')}
          </label>
        )}
      </div>
    </Modal>
  );
}
