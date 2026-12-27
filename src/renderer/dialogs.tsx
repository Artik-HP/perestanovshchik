// Окна меню «Данные»: порядок столбцов и строк, перенос по условию, транспонирование, перенос по адресу,
// перенос листа в другой файл. Окно только собирает параметры; выполняет их App через операции каталога.
import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { commandHelp } from '../core/command-help';
import { PRESET_CATEGORIES, catalogRecipes, type PresetCategory } from '../core/recipe-presets';
import { HelpDot } from './tips';
import type { AiSettingsPatch, AiSettingsView } from '../shared/ai';
import type { RecoveryItem } from '../service/types';
import { AiSettingsSection, aiPatch, type AiDraft } from './ai-settings';
import { t } from '../core/i18n';
import type { Condition } from '../core/condition-schema';
import { CONDITION_OPS, type CondOp } from '../shared/conditions';

export interface ColumnChoice {
  /** «Цена (B)» — для показа. */
  label: string;
  /** «#B» — ссылка для операции (строго буква, чтобы не спутать с заголовком). */
  ref: string;
}

export function Modal({
  title,
  children,
  onOk,
  onCancel,
  okLabel = t('dlg.apply'),
  okDisabled,
  testId,
  noCancel,
  cancelLabel = t('dlg.cancel'),
}: {
  title: string;
  children: ReactNode;
  onOk: () => void;
  onCancel: () => void;
  okLabel?: string;
  okDisabled?: boolean;
  testId: string;
  /** Окно без «Отмены» (только «Закрыть»). */
  noCancel?: boolean;
  cancelLabel?: string;
}) {
  const box = useRef<HTMLFormElement>(null);
  useEffect(() => {
    box.current?.querySelector<HTMLElement>('input, select, button:not(.help-dot)')?.focus();
  }, []);
  return (
    <div className="backdrop" onMouseDown={(e) => e.target === e.currentTarget && onCancel()}>
      <form
        ref={box}
        className="dialog form-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={title}
        data-testid={testId}
        onSubmit={(e) => {
          e.preventDefault();
          if (!okDisabled) onOk();
        }}
        onKeyDown={(e) => {
          if (e.key === 'Escape') {
            e.stopPropagation();
            onCancel();
          }
        }}
      >
        <h2>
          {title}
          <HelpDot id={`dlg.${testId}`} />
        </h2>
        {children}
        <div className="buttons">
          <button type="submit" className="primary" disabled={okDisabled} data-testid="ok">
            {okLabel}
          </button>
          {!noCancel && (
            <button type="button" className="bordered" onClick={onCancel}>
              {cancelLabel}
            </button>
          )}
        </div>
      </form>
    </div>
  );
}

const move = <T,>(list: T[], from: number, to: number): T[] => {
  const out = [...list];
  const [x] = out.splice(from, 1);
  out.splice(to, 0, x);
  return out;
};

export function RecoveryDialog({ items, onDone }: { items: RecoveryItem[]; onDone: (ids: string[] | null) => void }) {
  const [selected, setSelected] = useState(() => new Set(items.map((item) => item.id)));
  return (
    <Modal
      testId="recovery"
      title={t('dlg.recovery.title')}
      okLabel={t('dlg.recovery.restore')}
      okDisabled={selected.size === 0}
      onCancel={() => onDone(null)}
      onOk={() => onDone([...selected])}
    >
      <p>{t('dlg.recovery.text')}</p>
      <ul className="scroll recovery-files">
        {items.map((item) => (
          <li key={item.id}>
            <label>
              <input type="checkbox" checked={selected.has(item.id)} onChange={(e) => {
                setSelected((old) => {
                  const next = new Set(old);
                  if (e.target.checked) next.add(item.id);
                  else next.delete(item.id);
                  return next;
                });
              }} />
              <span><b>{item.name}</b><small>{new Date(item.time).toLocaleString('ru-RU')}{item.path && ` · ${item.path}`}</small></span>
            </label>
          </li>
        ))}
      </ul>
    </Modal>
  );
}

// ───────── Порядок столбцов ─────────

export function ColumnOrderDialog({ columns, onDone }: { columns: ColumnChoice[]; onDone: (order: number[] | null) => void }) {
  const [order, setOrder] = useState(() => columns.map((_, i) => i));
  const [cur, setCur] = useState(0);
  const [drag, setDrag] = useState<number | null>(null);
  const put = (to: number) => {
    const target = Math.max(0, Math.min(to, order.length - 1));
    setOrder(move(order, cur, target));
    setCur(target);
  };
  const changed = order.some((c, i) => c !== i);
  return (
    <Modal title={t('dlg.columnOrder.title')} testId="column-order" onOk={() => onDone(order)} onCancel={() => onDone(null)} okDisabled={!changed}>
      <p>{t('dlg.columnOrder.text')}</p>
      <div className="order-box">
        <ul className="order-list" role="listbox" aria-label={t('dlg.columnOrder.title')}>
          {order.map((c, i) => (
            <li
              key={c}
              role="option"
              aria-selected={i === cur}
              className={`${i === cur ? 'current' : ''} ${drag !== null && drag !== i ? 'droppable' : ''}`}
              draggable
              onClick={() => setCur(i)}
              onDragStart={() => {
                setDrag(i);
                setCur(i);
              }}
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                if (drag !== null && drag !== i) {
                  setOrder(move(order, drag, i));
                  setCur(i);
                }
                setDrag(null);
              }}
              onDragEnd={() => setDrag(null)}
            >
              {columns[c].label}
            </li>
          ))}
        </ul>
        <div className="order-buttons">
          <button type="button" onClick={() => put(cur - 1)} disabled={cur === 0}>
            {t('dlg.order.up')}
          </button>
          <button type="button" onClick={() => put(cur + 1)} disabled={cur === order.length - 1}>
            {t('dlg.order.down')}
          </button>
          <button type="button" onClick={() => put(0)} disabled={cur === 0}>
            {t('dlg.order.toStart')}
          </button>
          <button type="button" onClick={() => put(order.length - 1)} disabled={cur === order.length - 1}>
            {t('dlg.order.toEnd')}
          </button>
          <hr />
          <button
            type="button"
            onClick={() => setOrder([...order].sort((a, b) => columns[a].label.localeCompare(columns[b].label, 'ru')))}
          >
            {t('dlg.order.alphabet')}
          </button>
          <button type="button" onClick={() => setOrder([...order].reverse())}>
            {t('dlg.order.reverse')}
          </button>
          <button type="button" onClick={() => setOrder(columns.map((_, i) => i))} disabled={!changed}>
            {t('dlg.order.reset')}
          </button>
        </div>
      </div>
    </Modal>
  );
}

// ───────── Порядок строк (сортировка) ─────────

export interface SortKey {
  column: string;
  descending: boolean;
  customOrder?: string[];
}

type Dir = 'asc' | 'desc' | 'custom';

export function RowOrderDialog({ columns, onDone }: { columns: ColumnChoice[]; onDone: (keys: SortKey[] | null) => void }) {
  const [keys, setKeys] = useState<{ column: string; dir: Dir; custom: string }[]>([{ column: columns[0]?.ref ?? '', dir: 'asc', custom: '' }]);
  const patch = (i: number, p: Partial<(typeof keys)[number]>) => setKeys(keys.map((k, j) => (j === i ? { ...k, ...p } : k)));
  const listOf = (s: string) =>
    s
      .split(/[\n;,]/)
      .map((x) => x.trim())
      .filter(Boolean);
  const bad = keys.some((k) => k.dir === 'custom' && listOf(k.custom).length === 0);
  return (
    <Modal
      title={t('dlg.rowOrder.title')}
      testId="row-order"
      okDisabled={bad}
      onCancel={() => onDone(null)}
      onOk={() =>
        onDone(
          keys.map((k) => ({
            column: k.column,
            descending: k.dir === 'desc',
            customOrder: k.dir === 'custom' ? listOf(k.custom) : undefined,
          })),
        )
      }
    >
      <p>{t('dlg.rowOrder.text')}</p>
      {keys.map((k, i) => (
        <div className="form-row" key={i}>
          <span className="form-label">{t(i === 0 ? 'dlg.rowOrder.first' : 'dlg.rowOrder.then')}</span>
          <select aria-label={t('dlg.column')} value={k.column} onChange={(e) => patch(i, { column: e.target.value })}>
            {columns.map((c) => (
              <option key={c.ref} value={c.ref}>
                {c.label}
              </option>
            ))}
          </select>
          <select aria-label={t('dlg.rowOrder.dir')} value={k.dir} onChange={(e) => patch(i, { dir: e.target.value as Dir })}>
            <option value="asc">{t('dlg.rowOrder.asc')}</option>
            <option value="desc">{t('dlg.rowOrder.desc')}</option>
            <option value="custom">{t('dlg.rowOrder.custom')}</option>
          </select>
          {k.dir === 'custom' && <HelpDot id="field.custom" />}
          {keys.length > 1 && (
            <button type="button" title={t('dlg.remove')} onClick={() => setKeys(keys.filter((_, j) => j !== i))}>
              {t('dlg.removeMark')}
            </button>
          )}
          {k.dir === 'custom' && (
            <input
              className="wide"
              aria-label={t('dlg.rowOrder.customList')}
              placeholder={t('dlg.rowOrder.customPlaceholder')}
              value={k.custom}
              onChange={(e) => patch(i, { custom: e.target.value })}
            />
          )}
        </div>
      ))}
      {keys.length < 3 && (
        <button type="button" onClick={() => setKeys([...keys, { column: columns[0]?.ref ?? '', dir: 'asc', custom: '' }])}>
          {t('dlg.rowOrder.add')}
        </button>
      )}
    </Modal>
  );
}

// ───────── Переместить по условию ─────────

export type ConditionDraft = { column: string; op: CondOp; value: string };
const needsValue = (op: CondOp) => !['empty','notEmpty','number','text','formula','error','duplicate','unique'].includes(op);
export const conditionArgs = (conditions: ConditionDraft[]): Condition[] =>
  conditions.map((c) => ({ ...c, value: needsValue(c.op) ? c.value : undefined }));
export const invalidCondition = (c: ConditionDraft): boolean =>
  !c.column || (needsValue(c.op) && c.value.trim() === '' && c.op !== 'eq' && c.op !== 'ne');

export function ConditionFields({
  columns, conditions, join, onConditions, onJoin, optional = false,
}: {
  columns: ColumnChoice[];
  conditions: ConditionDraft[];
  join: 'and' | 'or';
  onConditions: (value: ConditionDraft[]) => void;
  onJoin: (value: 'and' | 'or') => void;
  optional?: boolean;
}) {
  const patch = (i: number, p: Partial<ConditionDraft>) => onConditions(conditions.map((c, j) => j === i ? { ...c, ...p } : c));
  return (
    <>
      {conditions.length > 1 && (
        <div className="form-row">
          <select aria-label={t('dlg.condition.join')} value={join} onChange={(e) => onJoin(e.target.value as 'and' | 'or')}>
            <option value="and">{t('dlg.condition.and')}</option>
            <option value="or">{t('dlg.condition.or')}</option>
          </select>
          <HelpDot id="field.join" />
        </div>
      )}
      {conditions.map((c, i) => (
        <div className="form-row" key={i}>
          <span className="form-label">{t('dlg.condition.where')}</span>
          <select aria-label={t('dlg.column')} value={c.column} onChange={(e) => patch(i, { column: e.target.value })}>
            {columns.map((x) => <option key={x.ref} value={x.ref}>{x.label}</option>)}
          </select>
          <select aria-label={t('dlg.condition.op')} value={c.op} onChange={(e) => patch(i, { op: e.target.value as CondOp })}>
            {CONDITION_OPS.map((op) => <option key={op} value={op}>{t(`dlg.condition.op.${op}`)}</option>)}
          </select>
          {needsValue(c.op) && <input aria-label={t('dlg.condition.value')} value={c.value} onChange={(e) => patch(i, { value: e.target.value })} />}
          {(optional || conditions.length > 1) && (
            <button type="button" title={t('dlg.remove')} onClick={() => onConditions(conditions.filter((_, j) => j !== i))}>
              {t('dlg.removeMark')}
            </button>
          )}
        </div>
      ))}
      <button type="button" disabled={!columns.length} onClick={() => onConditions([...conditions, { column: columns[0]?.ref ?? '', op: 'eq', value: '' }])}>
        {t('dlg.condition.add')}
      </button>
    </>
  );
}

export interface ConditionResult {
  conditions: Condition[];
  join: 'and' | 'or';
  to: 'start' | 'end' | 'newFile' | { sheet: string };
  /** Скопировать на лист, оставив строки на месте. */
  copy?: boolean;
}

export function ConditionDialog({
  columns,
  sheets,
  onDone,
}: {
  columns: ColumnChoice[];
  /** Другие листы файла — подсказки для «на лист». */
  sheets: string[];
  onDone: (r: ConditionResult | null) => void;
}) {
  const [conds, setConds] = useState<ConditionDraft[]>([{ column: columns[0]?.ref ?? '', op: 'eq', value: '' }]);
  const [join, setJoin] = useState<'and' | 'or'>('and');
  const [dest, setDest] = useState<'sheet' | 'start' | 'end' | 'newFile'>('sheet');
  const [sheet, setSheet] = useState(sheets[0] ?? t('dlg.condition.defaultSheet'));
  const [copy, setCopy] = useState(false);
  const bad = (dest === 'sheet' && !sheet.trim()) || conds.some(invalidCondition);
  return (
    <Modal
      title={t('dlg.condition.title')}
      testId="condition"
      okLabel={t('dlg.condition.ok')}
      okDisabled={bad}
      onCancel={() => onDone(null)}
      onOk={() =>
        onDone({
          conditions: conditionArgs(conds),
          join,
          to: dest === 'sheet' ? { sheet: sheet.trim() } : dest,
          copy: dest === 'sheet' && copy,
        })
      }
    >
      <p>{t('dlg.condition.text')}</p>
      <ConditionFields columns={columns} conditions={conds} join={join} onConditions={setConds} onJoin={setJoin} />
      <fieldset>
        <legend>
          {t('dlg.condition.dest')}
          <HelpDot id="field.dest" />
        </legend>
        <label>
          <input type="radio" checked={dest === 'sheet'} onChange={() => setDest('sheet')} />
          {t('dlg.condition.toSheet')}
          <input
            list="perest-sheets"
            aria-label={t('dlg.condition.sheetName')}
            value={sheet}
            disabled={dest !== 'sheet'}
            onChange={(e) => setSheet(e.target.value)}
          />
          <datalist id="perest-sheets">
            {sheets.map((s) => (
              <option key={s} value={s} />
            ))}
          </datalist>
        </label>
        <label>
          <input type="radio" checked={dest === 'start'} onChange={() => setDest('start')} />
          {t('dlg.condition.toStart')}
        </label>
        <label>
          <input type="radio" checked={dest === 'end'} onChange={() => setDest('end')} />
          {t('dlg.condition.toEnd')}
        </label>
        <label>
          <input type="radio" checked={dest === 'newFile'} onChange={() => setDest('newFile')} />
          {t('dlg.condition.toNewFile')}
        </label>
      </fieldset>
      <label>
        <input type="checkbox" checked={copy} disabled={dest !== 'sheet'} onChange={(e) => setCopy(e.target.checked)} />
        {t('dlg.condition.copy')}
        <HelpDot id="field.copy" />
      </label>
    </Modal>
  );
}

// ───────── Поле ввода (транспонирование, перенос по адресу) ─────────

export function InputDialog({
  title,
  text,
  placeholder,
  initial = '',
  allowEmpty,
  validate,
  warnOnly,
  testId,
  onDone,
}: {
  title: string;
  text: string;
  placeholder?: string;
  initial?: string;
  allowEmpty?: boolean;
  /** Текст ошибки или null, если ввод верный. */
  validate?: (v: string) => string | null;
  /** Сообщение validate — только предупреждение, ввод всё равно можно принять. */
  warnOnly?: boolean;
  testId: string;
  onDone: (v: string | null) => void;
}) {
  const [v, setV] = useState(initial);
  const err = v.trim() && validate ? validate(v) : null;
  return (
    <Modal title={title} testId={testId} okDisabled={(!!err && !warnOnly) || (!allowEmpty && !v.trim())} onOk={() => onDone(v.trim())} onCancel={() => onDone(null)}>
      <p>{text}</p>
      <input className="wide" aria-label={title} placeholder={placeholder} value={v} onChange={(e) => setV(e.target.value)} />
      {err && <div className={warnOnly ? 'hint' : 'form-error'}>{err}</div>}
    </Modal>
  );
}

// ───────── Лист в другой файл ─────────

export function SheetToFileDialog({
  sheet,
  docs,
  onDone,
}: {
  sheet: string;
  docs: { docId: string; name: string }[];
  onDone: (r: { docId: string; copy: boolean } | null) => void;
}) {
  const [docId, setDocId] = useState(docs[0]?.docId ?? '');
  const [copy, setCopy] = useState(false);
  return (
    <Modal title={t('dlg.sheetToFile.title')} testId="sheet-to-file" okDisabled={!docId} onOk={() => onDone({ docId, copy })} onCancel={() => onDone(null)}>
      <p>{docs.length ? t('dlg.sheetToFile.text', { sheet }) : t('dlg.sheetToFile.noDocs')}</p>
      {docs.length > 0 && (
        <>
          <select aria-label={t('dlg.sheetToFile.file')} value={docId} onChange={(e) => setDocId(e.target.value)}>
            {docs.map((d) => (
              <option key={d.docId} value={d.docId}>
                {d.name}
              </option>
            ))}
          </select>
          <label>
            <input type="checkbox" checked={copy} onChange={(e) => setCopy(e.target.checked)} />
            {t('dlg.sheetToFile.copy')}
          </label>
        </>
      )}
    </Modal>
  );
}

// ───────── Рецепты ─────────

export interface RecipeView {
  name: string;
  created: string;
  steps: { op: string; params: unknown; description: string }[];
}

export function RecipesDialog({
  recipes,
  canRun,
  onRun,
  onSave,
  onDelete,
  onExport,
  onImport,
  onAddPresets,
  onAddFromCatalog,
  onClose,
}: {
  recipes: RecipeView[];
  canRun: boolean;
  onRun: (name: string) => void;
  onSave: (r: RecipeView, oldName: string) => void;
  onDelete: (name: string) => void;
  onExport: () => void;
  onImport: () => void;
  onAddPresets: () => void;
  /** Добавить выбранные в каталоге образцов рецепты (по названиям). */
  onAddFromCatalog: (names: string[]) => void;
  onClose: () => void;
}) {
  const [open, setOpen] = useState<string | null>(null);
  const [draft, setDraft] = useState<RecipeView | null>(null);
  const [catalog, setCatalog] = useState(false);
  const [filter, setFilter] = useState('');
  const shown = useMemo(() => {
    const q = filter.trim().toLowerCase();
    return q ? recipes.filter((r) => `${r.name} ${r.steps.map((s) => s.description).join(' ')}`.toLowerCase().includes(q)) : recipes;
  }, [recipes, filter]);
  const edit = (r: RecipeView) => {
    setOpen(open === r.name ? null : r.name);
    setDraft(open === r.name ? null : structuredClone(r));
  };
  const changed = (r: RecipeView) => draft && open === r.name && JSON.stringify(draft) !== JSON.stringify(r);
  if (catalog) {
    return (
      <Modal title={t('dlg.catalog.title')} testId="recipe-catalog" okLabel={t('dlg.recipes.close')} onOk={onClose} onCancel={() => setCatalog(false)} noCancel>
        <PresetCatalog existing={new Set(recipes.map((r) => r.name.trim().toLowerCase()))} onAdd={onAddFromCatalog} onBack={() => setCatalog(false)} />
      </Modal>
    );
  }
  return (
    <Modal title={t('dlg.recipes.title')} testId="recipes" okLabel={t('dlg.recipes.close')} onOk={onClose} onCancel={onClose} noCancel>
      {recipes.length === 0 && <p>{t('dlg.recipes.empty')}</p>}
      {recipes.length > 6 && (
        <input
          type="search"
          className="wide"
          data-testid="recipe-search"
          data-tip="recipes.search"
          placeholder={t('dlg.recipes.search')}
          aria-label={t('dlg.recipes.search')}
          value={filter}
          onChange={(e) => setFilter(e.target.value)}
          onKeyDown={(e) => e.key === 'Enter' && e.preventDefault()}
        />
      )}
      {recipes.length > 0 && shown.length === 0 && <p className="hint">{t('dlg.recipes.nothingFound')}</p>}
      <ul className="recipe-list">
        {shown.map((r) => (
          <li key={r.name} data-testid="recipe">
            <div className="recipe-head">
              <b>{r.name}</b>
              <span className="log-meta">{t('dlg.recipes.stepCount', { n: r.steps.length })}</span>
              <span className="spacer" />
              <button type="button" disabled={!canRun} data-tip="recipes.run" onClick={() => onRun(r.name)}>
                {t('dlg.recipes.run')}
              </button>
              <button type="button" data-tip="recipes.steps" onClick={() => edit(r)}>
                {t(open === r.name ? 'dlg.recipes.hideSteps' : 'dlg.recipes.steps')}
              </button>
              <button type="button" data-tip="recipes.delete" onClick={() => onDelete(r.name)}>
                {t('dlg.recipes.delete')}
              </button>
            </div>
            {open === r.name && draft && (
              <div className="recipe-edit">
                <label className="form-row">
                  <span className="form-label">{t('dlg.recipes.rename')}</span>
                  <input value={draft.name} onChange={(e) => setDraft({ ...draft, name: e.target.value })} />
                </label>
                <ol>
                  {draft.steps.map((st, i) => (
                    <li key={i}>
                      <span className="step-text">{st.description || st.op}</span>
                      <button type="button" title={t('dlg.order.up')} disabled={i === 0} onClick={() => setDraft({ ...draft, steps: move(draft.steps, i, i - 1) })}>
                        {t('dlg.order.upMark')}
                      </button>
                      <button
                        type="button"
                        title={t('dlg.order.down')}
                        disabled={i === draft.steps.length - 1}
                        onClick={() => setDraft({ ...draft, steps: move(draft.steps, i, i + 1) })}
                      >
                        {t('dlg.order.downMark')}
                      </button>
                      <button
                        type="button"
                        title={t('dlg.remove')}
                        disabled={draft.steps.length === 1}
                        onClick={() => setDraft({ ...draft, steps: draft.steps.filter((_, j) => j !== i) })}
                      >
                        {t('dlg.removeMark')}
                      </button>
                    </li>
                  ))}
                </ol>
                <button type="button" className="primary" disabled={!changed(r) || !draft.name.trim()} onClick={() => onSave({ ...draft, name: draft.name.trim() }, r.name)}>
                  {t('dlg.recipes.save')}
                </button>
              </div>
            )}
          </li>
        ))}
      </ul>
      <div className="form-row">
        <button type="button" disabled={recipes.length === 0} data-tip="recipes.export" onClick={onExport}>
          {t('dlg.recipes.export')}
        </button>
        <button type="button" data-tip="recipes.import" onClick={onImport}>
          {t('dlg.recipes.import')}
        </button>
        <button type="button" data-tip="recipes.presets" onClick={onAddPresets}>
          {t('dlg.recipes.presets')}
        </button>
        <button type="button" className="primary" data-testid="open-catalog" data-tip="recipes.catalog" onClick={() => setCatalog(true)}>
          {t('dlg.recipes.catalog')}
        </button>
      </div>
    </Modal>
  );
}

// ───────── Каталог образцов ─────────

/** Сотни готовых рецептов по темам: поиск, выбор галочками, «Добавить выбранные». */
function PresetCatalog({ existing, onAdd, onBack }: { existing: Set<string>; onAdd: (names: string[]) => void; onBack: () => void }) {
  const all = useMemo(() => catalogRecipes(), []);
  const [cat, setCat] = useState<PresetCategory | 'all'>('all');
  const [q, setQ] = useState('');
  const [picked, setPicked] = useState<Set<string>>(() => new Set());
  const has = (name: string) => existing.has(name.trim().toLowerCase());
  const counts = useMemo(() => {
    const m = new Map<string, number>();
    for (const e of all) m.set(e.category, (m.get(e.category) ?? 0) + 1);
    return m;
  }, [all]);
  const shown = useMemo(() => {
    const low = q.trim().toLowerCase();
    return all.filter((e) => (cat === 'all' || e.category === cat) && (!low || `${e.recipe.name} ${e.recipe.steps.map((s) => s.description).join(' ')}`.toLowerCase().includes(low)));
  }, [all, cat, q]);
  const free = shown.filter((e) => !has(e.recipe.name));
  const chosen = [...picked].filter((n) => !has(n));
  const toggle = (name: string) =>
    setPicked((p) => {
      const next = new Set(p);
      if (!next.delete(name)) next.add(name);
      return next;
    });
  return (
    <div className="catalog" data-testid="catalog">
      <p>{t('dlg.catalog.text')}</p>
      <div className="catalog-body">
        <ul className="catalog-cats" aria-label={t('dlg.catalog.cats')}>
          {(['all', ...PRESET_CATEGORIES] as const).map((c) => (
            <li key={c}>
              <button type="button" className={cat === c ? 'current' : ''} data-tip="catalog.cat" onClick={() => setCat(c)}>
                <span>{t(`preset.cat.${c}`)}</span>
                <span className="log-meta">{c === 'all' ? all.length : counts.get(c)}</span>
              </button>
            </li>
          ))}
        </ul>
        <div className="catalog-main">
          <input
            type="search"
            className="wide"
            data-testid="catalog-search"
            data-tip="catalog.search"
            placeholder={t('dlg.catalog.search')}
            aria-label={t('dlg.catalog.search')}
            value={q}
            onChange={(e) => setQ(e.target.value)}
            onKeyDown={(e) => e.key === 'Enter' && e.preventDefault()}
          />
          <p className="hint" data-testid="catalog-count">
            {t('dlg.catalog.found', { n: shown.length, free: free.length, picked: chosen.length })}
          </p>
          <ul className="catalog-list">
            {shown.map((e) => {
              const name = e.recipe.name;
              const done = has(name);
              return (
                <li key={name} className={done ? 'done' : ''} data-testid="catalog-item">
                  <label>
                    <input type="checkbox" disabled={done} checked={done || picked.has(name)} onChange={() => toggle(name)} />
                    <span className="catalog-name">{name}</span>
                    {done && <span className="log-meta">{t('dlg.catalog.have')}</span>}
                  </label>
                  <div className="log-meta catalog-steps">{e.recipe.steps.map((s) => s.description).join(' → ')}</div>
                </li>
              );
            })}
          </ul>
          <div className="form-row">
            <button type="button" data-tip="catalog.back" onClick={onBack}>
              {t('dlg.catalog.back')}
            </button>
            <button type="button" disabled={free.length === 0} data-tip="catalog.selectAll" onClick={() => setPicked(new Set(free.map((e) => e.recipe.name)))}>
              {t('dlg.catalog.selectAll', { n: free.length })}
            </button>
            <button type="button" disabled={picked.size === 0} data-tip="catalog.clear" onClick={() => setPicked(new Set())}>
              {t('dlg.catalog.clear')}
            </button>
            <span className="spacer" />
            <button
              type="button"
              className="primary"
              data-testid="catalog-add"
              data-tip="catalog.add"
              disabled={chosen.length === 0}
              onClick={() => {
                onAdd(chosen);
                setPicked(new Set());
              }}
            >
              {t('dlg.catalog.add', { n: chosen.length })}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

// ───────── Справка «Все встроенные команды» ─────────

/** Примеры по группам; щелчок по примеру — вставить его в строку команд. */
export function CommandHelpDialog({ onDone }: { onDone: (example: string | null) => void }) {
  return (
    <Modal title={t('help.cmd.title')} testId="command-help" okLabel={t('dlg.close')} onOk={() => onDone(null)} onCancel={() => onDone(null)} noCancel>
      <div className="scroll command-help">
        <p>{t('help.cmd.text')}</p>
        {commandHelp().map((g) => (
          <section key={g.id}>
            <h4>{g.title}</h4>
            {g.id === 'condition' && <p className="hint">{t('help.cmd.conditions')}</p>}
            {g.id === 'combined' && <p className="hint">{t('help.cmd.combined.hint')}</p>}
            <ul>
              {g.examples.map((ex) => (
                <li key={ex}>
                  <button type="button" className="example" title={t('help.cmd.insert')} onClick={() => onDone(ex)}>
                    {ex}
                  </button>
                </li>
              ))}
            </ul>
          </section>
        ))}
      </div>
    </Modal>
  );
}

// ───────── Настройки ─────────

export interface Settings {
  showPlan: boolean;
  /** Показывать подсказки при наведении мыши (кнопки «?» работают всегда). */
  tips: boolean;
  /** Предлагать ключ OpenRouter, когда команда не понята. */
  offerAi?: boolean;
}

export interface SettingsResult {
  settings: Settings;
  /** Изменения настроек ИИ (ключ сохраняется сразу кнопкой, сюда не входит). */
  ai?: AiSettingsPatch;
}

export function SettingsDialog({ settings, ai, onDone }: { settings: Settings; ai: AiSettingsView | null; onDone: (s: SettingsResult | null) => void }) {
  const [s, setS] = useState(settings);
  const [view, setView] = useState(ai);
  const [draft, setDraft] = useState<AiDraft | null>(ai && { enabled: ai.enabled, model: ai.model, sampleRows: ai.sampleRows, strong: ai.strong });
  return (
    <Modal
      title={t('dlg.settings.title')}
      testId="settings"
      onOk={() => onDone({ settings: s, ai: view && draft ? aiPatch(view, draft) : undefined })}
      onCancel={() => onDone(null)}
    >
      <label className="form-row">
        <input type="checkbox" data-testid="setting-plan" checked={s.showPlan} onChange={(e) => setS({ ...s, showPlan: e.target.checked })} />
        {t('dlg.settings.showPlan')}
        <HelpDot id="settings.showPlan" />
      </label>
      <label className="form-row">
        <input type="checkbox" data-testid="setting-offer-ai" checked={s.offerAi !== false} onChange={(e) => setS({ ...s, offerAi: e.target.checked })} />
        {t('dlg.settings.offerAi')}
        <HelpDot id="settings.offerAi" />
      </label>
      <p className="hint">{t('dlg.settings.showPlanHint')}</p>
      <label className="form-row">
        <input type="checkbox" data-testid="setting-tips" checked={s.tips !== false} onChange={(e) => setS({ ...s, tips: e.target.checked })} />
        {t('dlg.settings.tips')}
        <HelpDot id="settings.tips" />
      </label>
      <p className="hint">{t('dlg.settings.tipsHint')}</p>
      {view && draft && <AiSettingsSection view={view} draft={draft} onView={setView} onDraft={setDraft} />}
    </Modal>
  );
}
