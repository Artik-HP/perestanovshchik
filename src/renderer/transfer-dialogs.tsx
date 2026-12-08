// Окна новых перемещений (меню «Данные»): универсальная форма для простых операций и окно
// «Перенести значения по ключу» с предпросмотром. Окна только собирают параметры; выполняет App.
import { useEffect, useMemo, useState } from 'react';
import { colToLetters, lettersToCol } from '../core/address';
import { t } from '../core/i18n';
import type { KeyPreview, KeyPreviewResult, KeyTransferOptions } from '../service/types';
import { conditionArgs, ConditionFields, invalidCondition, Modal, type ColumnChoice, type ConditionDraft } from './dialogs';
import { HelpDot } from './tips';

// ───────── универсальная форма ─────────

export type FormField = (
  | { id: string; kind: 'column'; label: string; initial?: number; optional?: boolean }
  | { id: string; kind: 'columns'; label: string }
  | { id: string; kind: 'sheet'; label: string; sheets: string[] }
  /** Столбец листа, выбранного в поле `of`; пустое значение — «как в этой таблице». */
  | { id: string; kind: 'otherColumn'; label: string; of: string }
  | { id: string; kind: 'choice'; label: string; options: { value: string; label: string }[]; initial?: string }
  | { id: string; kind: 'check'; label: string; initial?: boolean }
  | { id: string; kind: 'text'; label: string; placeholder?: string; initial?: string; optional?: boolean }
) & {
  /** Код подсказки для кнопки «?» рядом с названием поля (tip.<код> в ru.json). */
  help?: string;
};

export type FormValues = Record<string, string | boolean | string[]>;

function initialOf(f: FormField, columns: ColumnChoice[]): string | boolean | string[] {
  switch (f.kind) {
    case 'column':
      return f.optional ? '' : (columns[f.initial ?? 0] ?? columns[0])?.ref ?? '';
    case 'columns':
      return [];
    case 'sheet':
      return f.sheets[0] ?? '';
    case 'otherColumn':
      return '';
    case 'choice':
      return f.initial ?? f.options[0]?.value ?? '';
    case 'check':
      return f.initial ?? false;
    case 'text':
      return f.initial ?? '';
  }
}

export function FormDialog({
  title,
  text,
  okLabel,
  fields,
  columns,
  headersOf,
  testId,
  onDone,
}: {
  title: string;
  text: string;
  okLabel: string;
  fields: FormField[];
  columns: ColumnChoice[];
  /** Заголовки столбцов листа текущего файла — для полей «столбец другого листа». */
  headersOf: (sheet: string) => Promise<string[]>;
  testId: string;
  onDone: (v: FormValues | null) => void;
}) {
  const [v, setV] = useState<FormValues>(() => Object.fromEntries(fields.map((f) => [f.id, initialOf(f, columns)])));
  const [headers, setHeaders] = useState<Record<string, string[]>>({});
  const set = (id: string, val: string | boolean | string[]) => setV((x) => ({ ...x, [id]: val }));

  useEffect(() => {
    for (const f of fields) {
      if (f.kind !== 'otherColumn') continue;
      const sheet = v[f.of] as string;
      if (sheet && !headers[sheet]) headersOf(sheet).then((h) => setHeaders((x) => ({ ...x, [sheet]: h })), () => undefined);
    }
  }, [v, fields, headers, headersOf]);

  const missing = fields.some((f) => (f.kind === 'text' && !f.optional && !(v[f.id] as string).trim()) || (f.kind === 'sheet' && !v[f.id]));
  return (
    <Modal title={title} testId={testId} okLabel={okLabel} okDisabled={missing} onCancel={() => onDone(null)} onOk={() => onDone(v)}>
      <p>{text}</p>
      {fields.map((f) => (
        <div className="form-row" key={f.id}>
          {f.kind === 'check' ? (
            <label>
              <input type="checkbox" checked={v[f.id] as boolean} onChange={(e) => set(f.id, e.target.checked)} />
              {f.label}
              {f.help && <HelpDot id={f.help} />}
            </label>
          ) : f.kind === 'columns' ? (
            <fieldset className="wide">
              <legend>
                {f.label}
                {f.help && <HelpDot id={f.help} />}
              </legend>
              {columns.map((c) => (
                <label key={c.ref}>
                  <input
                    type="checkbox"
                    checked={(v[f.id] as string[]).includes(c.ref)}
                    onChange={(e) => set(f.id, e.target.checked ? [...(v[f.id] as string[]), c.ref] : (v[f.id] as string[]).filter((x) => x !== c.ref))}
                  />
                  {c.label}
                </label>
              ))}
            </fieldset>
          ) : (
            <>
              <span className="form-label">{f.label}</span>
              {f.help && <HelpDot id={f.help} />}
              {f.kind === 'column' && (
                <select aria-label={f.label} value={v[f.id] as string} onChange={(e) => set(f.id, e.target.value)}>
                  {f.optional && <option value="">{t('dlg.form.none')}</option>}
                  {columns.map((c) => (
                    <option key={c.ref} value={c.ref}>
                      {c.label}
                    </option>
                  ))}
                </select>
              )}
              {f.kind === 'sheet' && (
                <select aria-label={f.label} value={v[f.id] as string} onChange={(e) => set(f.id, e.target.value)}>
                  {f.sheets.map((s) => (
                    <option key={s} value={s}>
                      {s}
                    </option>
                  ))}
                </select>
              )}
              {f.kind === 'otherColumn' && (
                <select aria-label={f.label} value={v[f.id] as string} onChange={(e) => set(f.id, e.target.value)}>
                  <option value="">{t('dlg.form.sameAsHere')}</option>
                  {(headers[v[f.of] as string] ?? []).map((h, i) => (
                    <option key={i} value={h || `#${colToLetters(i)}`}>
                      {h ? `${h} (${colToLetters(i)})` : colToLetters(i)}
                    </option>
                  ))}
                </select>
              )}
              {f.kind === 'choice' && (
                <select aria-label={f.label} value={v[f.id] as string} onChange={(e) => set(f.id, e.target.value)}>
                  {f.options.map((o) => (
                    <option key={o.value} value={o.value}>
                      {o.label}
                    </option>
                  ))}
                </select>
              )}
              {f.kind === 'text' && (
                <input aria-label={f.label} placeholder={f.placeholder} value={v[f.id] as string} onChange={(e) => set(f.id, e.target.value)} />
              )}
            </>
          )}
        </div>
      ))}
    </Modal>
  );
}

/** Поля «Куда отправить строки»: на лист, в конец или в начало; плюс «скопировать». */
export function destinationFields(defaultSheet: string): FormField[] {
  return [
    {
      id: 'where',
      kind: 'choice',
      label: t('dlg.tidy.where'),
      help: 'field.dest',
      options: [
        { value: 'sheet', label: t('dlg.tidy.whereSheet') },
        { value: 'end', label: t('dlg.tidy.whereEnd') },
        { value: 'start', label: t('dlg.tidy.whereStart') },
      ],
    },
    { id: 'sheet', kind: 'text', label: t('dlg.tidy.sheet'), initial: defaultSheet, optional: true },
    { id: 'copy', kind: 'check', label: t('dlg.tidy.copy'), help: 'field.copy' },
  ];
}

/** Ответ формы → параметры `to` и `copy` операций (копия возможна только на лист). */
export function destinationOf(v: FormValues): { to: { sheet: string } | 'start' | 'end'; copy?: true } {
  const name = ((v.sheet as string | undefined) ?? '').trim();
  if (v.where === 'start' || v.where === 'end') return { to: v.where };
  return { to: { sheet: name }, ...(v.copy ? { copy: true as const } : {}) };
}

// ───────── «Перенести значения по ключу» ─────────

export interface KeyDialogDoc {
  docId: string;
  name: string;
  sheets: { id: number; name: string }[];
}

export type KeyDialogResult = Omit<KeyTransferOptions, 'label' | 'askOverwrite'>;

interface Source {
  docId: string;
  sheet: number;
  label: string;
}

const norm = (s: string) => s.trim().toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' '); // i18n-ok: «ё» → «е»

/** Ссылка на столбец по номеру: строго буква, чтобы не спутать с одинаковыми заголовками. */
const ref = (i: number) => `#${colToLetters(i)}`;

export function KeyTransferDialog({
  docs,
  current,
  headersOf,
  preview,
  onDone,
}: {
  docs: KeyDialogDoc[];
  /** Куда переносится: текущий лист текущего файла. */
  current: { docId: string; sheet: number };
  headersOf: (docId: string, sheet: number) => Promise<string[]>;
  preview: (o: KeyDialogResult) => Promise<KeyPreviewResult>;
  onDone: (r: KeyDialogResult | null) => void;
}) {
  const cur = docs.find((d) => d.docId === current.docId)!;
  const curSheet = cur.sheets.find((s) => s.id === current.sheet)!;
  const sources = useMemo<Source[]>(
    () =>
      docs.flatMap((d) =>
        d.sheets
          .filter((s) => !(d.docId === current.docId && s.id === current.sheet))
          .map((s) => ({ docId: d.docId, sheet: s.id, label: d.docId === current.docId ? s.name : t('dlg.key.fileSheet', { doc: d.name, sheet: s.name }) })),
      ),
    [docs, current.docId, current.sheet],
  );

  const [src, setSrc] = useState(0);
  const [toHeaders, setToHeaders] = useState<string[]>([]);
  const [fromHeaders, setFromHeaders] = useState<string[]>([]);
  // Пустое значение — «определить автоматически» (программа сама найдёт общий столбец-ключ).
  const [keyTo, setKeyTo] = useState('');
  const [keyFrom, setKeyFrom] = useState('');
  const [extraKeys, setExtraKeys] = useState<{ from: string; to: string }[]>([]);
  const [columnMode, setColumnMode] = useState<'all' | 'named' | 'manual'>('all');
  const [picked, setPicked] = useState<string[]>([]);
  const [mappings, setMappings] = useState<{ from: string; to: string }[]>([{ from: '', to: '' }]);
  const [fill, setFill] = useState<'empty' | 'all'>('empty');
  const [rowMode, setRowMode] = useState<'matched' | 'both' | 'missing'>('matched');
  const [keepFormulas, setKeepFormulas] = useState(false);
  const [conditions, setConditions] = useState<ConditionDraft[]>([]);
  const [join, setJoin] = useState<'and' | 'or'>('and');
  const [skipDuplicates, setSkipDuplicates] = useState(false);
  const [move, setMove] = useState(false);
  const [view, setView] = useState<{ options: KeyDialogResult; preview?: KeyPreview; error?: string } | null>(null);

  useEffect(() => {
    headersOf(current.docId, current.sheet).then(setToHeaders, () => undefined);
  }, [current.docId, current.sheet, headersOf]);

  useEffect(() => {
    const s = sources[src];
    if (!s) return;
    let active = true;
    headersOf(s.docId, s.sheet).then((h) => {
      if (active) setFromHeaders(h);
    }, () => undefined);
    return () => { active = false; };
  }, [src, sources, headersOf]);

  const options = useMemo<KeyDialogResult | null>(() => {
    const s = sources[src];
    if (!s) return null;
    if (extraKeys.length && (!keyFrom || !keyTo || extraKeys.some((k) => !k.from || !k.to))) return null;
    if (columnMode === 'named' && picked.length === 0) return null;
    if (columnMode === 'manual' && mappings.some((pair) => !pair.from || !pair.to)) return null;
    if (conditions.some(invalidCondition)) return null;
    return {
      from: { docId: s.docId, sheet: s.sheet },
      to: { docId: current.docId, sheet: current.sheet },
      key: extraKeys.length ? [keyTo, ...extraKeys.map((k) => k.to)] : keyTo || undefined,
      fromKey: extraKeys.length ? [keyFrom, ...extraKeys.map((k) => k.from)] : keyFrom || undefined,
      columns: columnMode === 'manual' ? mappings : columnMode === 'named' ? picked : undefined,
      fill: rowMode === 'missing' ? 'empty' : fill,
      addMissing: rowMode === 'both',
      onlyMissing: rowMode === 'missing',
      keepFormulas,
      sourceFilter: conditions.length ? { conditions: conditionArgs(conditions), join } : undefined,
      skipDuplicates,
      move,
    };
  }, [sources, src, current.docId, current.sheet, keyTo, keyFrom, extraKeys, columnMode, picked, mappings, fill, rowMode, keepFormulas, conditions, join, skipDuplicates, move]);

  const currentView = options && view?.options === options ? view : null;
  const p = currentView?.preview;
  const common = useMemo(() => {
    const indices = (keys: string[], found?: number[]) => new Set(found ?? keys.filter(Boolean).map((k) => lettersToCol(k.slice(1))));
    const from = indices([keyFrom, ...extraKeys.map((k) => k.from)], p?.sourceKeyColumns);
    const to = indices([keyTo, ...extraKeys.map((k) => k.to)], p?.targetKeyColumns);
    return [...new Set(fromHeaders.filter((h, i) => h && !from.has(i) && toHeaders.some((x, j) => !to.has(j) && norm(x) === norm(h))))];
  }, [fromHeaders, toHeaders, keyFrom, keyTo, extraKeys, p]);

  // Предпросмотр пересчитывается при каждом изменении (с небольшой задержкой).
  useEffect(() => {
    if (!options) {
      setView(null);
      return;
    }
    let alive = true;
    const id = setTimeout(() => {
      preview(options).then(
        (r) => {
          if (alive) setView(r.ok ? { options, preview: r.preview } : { options, error: r.error.message });
        },
        () => {
          if (alive) setView({ options, error: t('dlg.key.previewError') });
        },
      );
    }, 200);
    return () => {
      alive = false;
      clearTimeout(id);
    };
  }, [options, preview]);

  const choices = (headers: string[]) => headers.map((h, i) => ({ ref: ref(i), label: h ? `${h} (${colToLetters(i)})` : colToLetters(i) }));
  const columnOptions = (headers: string[]) => choices(headers).map((choice) => <option key={choice.ref} value={choice.ref}>{choice.label}</option>);
  const canRun = !!p && (p.count > 0 || p.added > 0);
  const updateExtra = (index: number, side: 'from' | 'to', value: string) => {
    setExtraKeys((keys) => keys.map((k, i) => i === index ? { ...k, [side]: value } : k));
    setPicked([]);
  };
  const updateMapping = (index: number, side: 'from' | 'to', value: string) => {
    setMappings((pairs) => pairs.map((pair, i) => i === index ? { ...pair, [side]: value } : pair));
  };

  return (
    <Modal
      title={t('dlg.key.title')}
      testId="key-transfer"
      okLabel={t('dlg.key.ok')}
      okDisabled={!options || !canRun}
      onCancel={() => onDone(null)}
      onOk={() => options && p && onDone({ ...options, expectedVersions: p.versions })}
    >
      <p>{t('dlg.key.text', { sheet: curSheet.name, file: cur.name })}</p>
      {sources.length === 0 ? (
        <div className="form-error">{t('dlg.key.noSource')}</div>
      ) : (
        <>
          <div className="form-row">
            <span className="form-label">{t('dlg.key.from')}</span>
            <select aria-label={t('dlg.key.from')} value={src} onChange={(e) => {
              setSrc(Number(e.target.value));
              setFromHeaders([]);
              setKeyFrom('');
              setExtraKeys([]);
              setPicked([]);
              setMappings([{ from: '', to: '' }]);
              setConditions([]);
              setJoin('and');
            }}>
              {sources.map((s, i) => (
                <option key={i} value={i}>
                  {s.label}
                </option>
              ))}
            </select>
          </div>
          <div className="form-row">
            <span className="form-label">{t('dlg.key.keyFrom')}</span>
            <HelpDot id="field.key" />
            <select aria-label={t('dlg.key.keyFrom')} value={keyFrom} onChange={(e) => { setKeyFrom(e.target.value); setPicked([]); }}>
              <option value="">{t('dlg.key.auto')}</option>
              {columnOptions(fromHeaders)}
            </select>
            <span className="form-label">{t('dlg.key.keyTo')}</span>
            <select aria-label={t('dlg.key.keyTo')} value={keyTo} onChange={(e) => { setKeyTo(e.target.value); setPicked([]); }}>
              <option value="">{t('dlg.key.auto')}</option>
              {columnOptions(toHeaders)}
            </select>
          </div>
          {extraKeys.map((key, i) => (
            <div className="form-row" key={i}>
              <label>
                {t('dlg.key.partFrom', { n: i + 2 })}
                <select value={key.from} onChange={(e) => updateExtra(i, 'from', e.target.value)}>
                  <option value="">{t('dlg.key.chooseColumn')}</option>
                  {columnOptions(fromHeaders)}
                </select>
              </label>
              <label>
                {t('dlg.key.partTo', { n: i + 2 })}
                <select value={key.to} onChange={(e) => updateExtra(i, 'to', e.target.value)}>
                  <option value="">{t('dlg.key.chooseColumn')}</option>
                  {columnOptions(toHeaders)}
                </select>
              </label>
              <button type="button" onClick={() => { setExtraKeys((keys) => keys.filter((_, j) => i !== j)); setPicked([]); }}>
                {t('dlg.key.removePart')}
              </button>
            </div>
          ))}
          <div className="form-row">
            <button type="button" disabled={!keyFrom || !keyTo} onClick={() => setExtraKeys((keys) => [...keys, { from: '', to: '' }])}>
              {t('dlg.key.addPart')}
            </button>
            <HelpDot id="field.compositeKey" />
          </div>
          <fieldset data-testid="key-source-filter">
            <legend>
              {t('dlg.key.sourceFilter')}
              <HelpDot id="field.keySourceFilter" />
            </legend>
            <ConditionFields columns={choices(fromHeaders)} conditions={conditions} join={join} onConditions={setConditions} onJoin={setJoin} optional />
          </fieldset>
          <fieldset>
            <legend>
              {t('dlg.key.rowMode')}
              <HelpDot id="field.addMissing" />
            </legend>
            <label>
              <input type="radio" checked={rowMode === 'matched'} onChange={() => setRowMode('matched')} />
              {t('dlg.key.existingOnly')}
            </label>
            <label>
              <input type="radio" checked={rowMode === 'both'} onChange={() => setRowMode('both')} />
              {t('dlg.key.add')}
            </label>
            <label>
              <input type="radio" checked={rowMode === 'missing'} onChange={() => setRowMode('missing')} />
              {t('dlg.key.onlyMissing')}
            </label>
          </fieldset>
          <fieldset>
            <legend>{t('dlg.key.what')}</legend>
            <label>
              <input type="radio" checked={columnMode === 'all'} onChange={() => setColumnMode('all')} />
              {t('dlg.key.allCols')}
            </label>
            <label>
              <input type="radio" checked={columnMode === 'named'} onChange={() => setColumnMode('named')} />
              {t('dlg.key.someCols')}
            </label>
            <label>
              <input type="radio" checked={columnMode === 'manual'} onChange={() => setColumnMode('manual')} />
              {t('dlg.key.manualCols')}
              <HelpDot id="field.columnMapping" />
            </label>
            {columnMode === 'named' &&
              common.map((h) => (
                <label key={h} className="indent">
                  <input
                    type="checkbox"
                    checked={picked.includes(h)}
                    onChange={(e) => setPicked(e.target.checked ? [...picked, h] : picked.filter((x) => x !== h))}
                  />
                  {h}
                </label>
              ))}
            {columnMode === 'manual' && <>
              {mappings.map((pair, i) => (
                <div className="form-row" key={i}>
                  <label>
                    {t('dlg.key.mapFrom', { n: i + 1 })}
                    <select value={pair.from} onChange={(e) => updateMapping(i, 'from', e.target.value)}>
                      <option value="">{t('dlg.key.chooseColumn')}</option>
                      {columnOptions(fromHeaders)}
                    </select>
                  </label>
                  <label>
                    {t('dlg.key.mapTo', { n: i + 1 })}
                    <select value={pair.to} onChange={(e) => updateMapping(i, 'to', e.target.value)}>
                      <option value="">{t('dlg.key.chooseColumn')}</option>
                      {columnOptions(toHeaders)}
                    </select>
                  </label>
                  <button type="button" disabled={mappings.length === 1} onClick={() => setMappings((pairs) => pairs.filter((_, j) => i !== j))}>
                    {t('dlg.key.removeMapping')}
                  </button>
                </div>
              ))}
              <button type="button" onClick={() => setMappings((pairs) => [...pairs, { from: '', to: '' }])}>
                {t('dlg.key.addMapping')}
              </button>
            </>}
          </fieldset>
          {rowMode !== 'missing' && <fieldset>
            <legend>
              {t('dlg.key.fill')}
              <HelpDot id="field.fill" />
            </legend>
            <label>
              <input type="radio" checked={fill === 'empty'} onChange={() => setFill('empty')} />
              {t('dlg.key.fillEmpty')}
            </label>
            <label>
              <input type="radio" checked={fill === 'all'} onChange={() => setFill('all')} />
              {t('dlg.key.fillAll')}
            </label>
            {fill === 'all' && <label>
              <input type="checkbox" checked={keepFormulas} onChange={(e) => setKeepFormulas(e.target.checked)} />
              {t('dlg.key.keepFormulas')}
              <HelpDot id="field.keyKeepFormulas" />
            </label>}
          </fieldset>}
          <label>
            <input type="checkbox" checked={move} onChange={(e) => setMove(e.target.checked)} />
            {t('dlg.key.move')}
            <HelpDot id="field.moveSource" />
          </label>
          <label>
            <input type="checkbox" checked={skipDuplicates} onChange={(e) => setSkipDuplicates(e.target.checked)} />
            {t('dlg.key.skipDuplicates')}
            <HelpDot id="field.skipDuplicates" />
          </label>
          <div className="key-preview" data-testid="key-preview" aria-live="polite">
            <b>{t('dlg.key.preview')}</b>
            {currentView?.error && <div className="form-error">{currentView.error}</div>}
            {p && (
              <>
                <div>{t('dlg.key.previewText', { count: p.count, rows: p.rows, busy: p.busy, replaced: p.replaced, added: p.added, missing: p.missingTotal })}</div>
                <div className="hint">{t('dlg.key.matched', { n: p.matched })}</div>
                {(!keyTo || !keyFrom) && <div className="hint">{t('dlg.key.found', { from: p.keyFrom, to: p.keyTo })}</div>}
                {p.blankKeys > 0 && <div className="hint">{t('dlg.key.blankKeys', { n: p.blankKeys })}</div>}
                {(p.duplicatesFrom > 0 || p.duplicatesTo > 0) && (
                  <div className="hint">{t(skipDuplicates ? 'dlg.key.duplicatesFound' : 'dlg.key.duplicates', { from: p.duplicatesFrom, to: p.duplicatesTo })}</div>
                )}
                {p.skippedDuplicates > 0 && <div className="hint">{t('note.keySkippedDuplicates', { n: p.skippedDuplicates })}</div>}
                {p.mergedTargets > 0 && <div className="hint">{t('note.keyMergedTargets', { n: p.mergedTargets })}</div>}
                {p.filteredRows > 0 && <div className="hint">{t('note.keyFilteredRows', { n: p.filteredRows })}</div>}
                {p.existingRows > 0 && <div className="hint">{t('note.keyExistingRows', { n: p.existingRows })}</div>}
                {p.protectedFormulas > 0 && <div className="hint">{t('note.keyProtectedFormulas', { n: p.protectedFormulas })}</div>}
                {p.missingFormulas && <div className="hint">{t('note.addedFormulas')}</div>}
                {p.missingTotal > 0 && (
                  <div className="hint">{t('dlg.key.previewMissing', { list: p.missing.slice(0, 5).join(', ') + (p.missingTotal > 5 ? ', …' : '') })}</div>
                )}
                {!canRun && <div className="hint">{t('dlg.key.nothing')}</div>}
                {p.examples.length > 0 && (
                  <details>
                    <summary>{t('dlg.key.examples')}</summary>
                    <table className="key-preview-examples">
                      <thead><tr>
                        <th>{t('dlg.key.exampleFrom')}</th><th>{t('dlg.key.exampleTo')}</th>
                        <th>{t('dlg.key.exampleBefore')}</th><th>{t('dlg.key.exampleAfter')}</th>
                      </tr></thead>
                      <tbody>{p.examples.map((example) => (
                        <tr key={example.to}>
                          <td>{example.from}</td><td>{example.to}</td><td>{example.before}</td><td>{example.after}</td>
                        </tr>
                      ))}</tbody>
                    </table>
                  </details>
                )}
              </>
            )}
            {extraKeys.some((k) => !k.from || !k.to || !keyFrom || !keyTo) && <div className="hint">{t('dlg.key.incomplete')}</div>}
            {columnMode === 'named' && picked.length === 0 && <div className="hint">{t('dlg.key.pick')}</div>}
            {columnMode === 'manual' && mappings.some((pair) => !pair.from || !pair.to) && <div className="hint">{t('dlg.key.incompleteMapping')}</div>}
            {conditions.some(invalidCondition) && <div className="hint">{t('dlg.key.incompleteFilter')}</div>}
          </div>
        </>
      )}
    </Modal>
  );
}
