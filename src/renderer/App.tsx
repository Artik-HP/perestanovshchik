// Главное окно: файлы, листы, таблица, панели. Каждое действие сводится к вызову операции каталога.
import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import type { Rect } from '../core/address';
import { t } from '../core/i18n';
import { colToLetters, lettersToCol, parseSheetRange } from '../core/address';
import type { AiSettingsView } from '../shared/ai';
import type {
  AiUsage,
  CellInfo,
  CommandBy,
  CommandResult,
  DocInfo,
  HistoryItem,
  KeyTransferOptions,
  OpCallDTO,
  RecipeDTO,
  RecipeStepDTO,
  ReportDTO,
  SheetLayout,
  Stats,
  TransferFrom,
  TransferOptions,
  TransferTo,
  UndoResult,
} from '../service/types';
import { replaceColumn, rowSpecs as parseRowSpecs } from '../core/commands';
import { teaching } from '../core/phrases';
import { isRepeat } from '../core/ui-words';
import type { TemplateEnv } from '../core/templates';
import { AiConnectDialog, PhrasesDialog, TemplatesDialog, type ConnectReason, type PhraseDraft, type TemplateResult } from './words-dialogs';
import { CommandBar, CommandLog, type CommandBarHandle, type LogEntry } from './commandbar';
import { HelpDialog } from './help';
import { destinationFields, destinationOf, FormDialog, KeyTransferDialog, reportFilterOptions, type FormValues, type KeyDialogResult } from './transfer-dialogs';
import type { ReportFilter } from '../service/types';
import { MENU, TEMPLATE_COMMANDS } from '../shared/commands';
import { TipLayer } from './tips';
import {
  MAX_COL,
  MAX_ROW,
  cellSel,
  clampRect,
  planCols,
  planDrop,
  planPaste,
  planRows,
  planShiftInsert,
  rangeRef,
  selCols,
  selRows,
  parseAddressMove,
  type Drop,
  type Planned,
  type Sel,
} from './actions';
import {
  ColumnOrderDialog,
  CommandHelpDialog,
  ConditionDialog,
  InputDialog,
  RecipesDialog,
  RecoveryDialog,
  RowOrderDialog,
  SettingsDialog,
  SheetToFileDialog,
  type ColumnChoice,
  type Settings,
  type SettingsResult,
} from './dialogs';
import {
  ContextMenu,
  Dialog,
  DocTabs,
  FormulaBar,
  HistoryPanel,
  SheetTabs,
  ShortcutsBody,
  StatusBar,
  Toolbar,
  type DialogSpec,
  type MenuItem,
} from './components';
import { Grid, type GridHandle } from './grid/Grid';
import { CoreError, core } from './rpc';

interface Mark {
  docId: string;
  sheet: number;
  sheetName: string;
  sel: Sel;
  mode: 'cut' | 'copy';
}

type Status = { text: string; kind: 'info' | 'hint' | 'error' };

/** Панель с таблицей. В режиме «Два файла рядом» их две, у каждой свой файл, лист и выделение. */
interface Pane {
  docId: string | null;
  sheet: number | null;
  sel: Sel;
}

/** Ошибки ИИ, после которых подсказка встроенных команд не нужна. */
const NO_HINT = new Set(['cancelled', 'noAction', 'failed']);

const newPane = (docId: string | null = null): Pane => ({ docId, sheet: null, sel: cellSel(0, 0) });

/** Лист панели: выбранный, если он ещё есть в файле, иначе первый. */
const sheetOf = (p: Pane, d: DocInfo | undefined): number =>
  d ? (d.sheets.some((s) => s.id === p.sheet) ? p.sheet! : d.sheets[0].id) : -1;

/** Совпадает ли нажатие с сочетанием вида «CmdOrCtrl+Shift+S». Сравниваем по физической клавише:
 *  при русской раскладке e.key для Ctrl+Z — «я», а e.code — «KeyZ». */
function keyMatches(e: KeyboardEvent, key: string): boolean {
  const parts = key.split('+').filter(Boolean);
  const k = key.endsWith('++') ? '+' : parts.at(-1)!;
  const need = { ctrl: parts.includes('CmdOrCtrl'), shift: parts.includes('Shift'), alt: parts.includes('Alt') };
  if (e.ctrlKey !== need.ctrl || e.shiftKey !== need.shift || e.altKey !== need.alt) return false;
  const codes: Record<string, string[]> = {
    Up: ['ArrowUp'],
    Down: ['ArrowDown'],
    Left: ['ArrowLeft'],
    Right: ['ArrowRight'],
    Home: ['Home'],
    End: ['End'],
    Escape: ['Escape'],
    F1: ['F1'],
    F6: ['F6'],
    '=': ['Equal', 'NumpadAdd'],
    '-': ['Minus', 'NumpadSubtract'],
    '0': ['Digit0', 'Numpad0'],
    '/': ['Slash', 'NumpadDivide'],
  };
  if (codes[k]) return codes[k].includes(e.code);
  return e.code === `Key${k.toUpperCase()}`;
}

const FROM_COMMAND_BAR = new Set(['templates', 'phrases', 'commandHelp', 'toggleLog', 'recipes']);

export function App() {
  const [docs, setDocs] = useState<DocInfo[]>([]);
  const [panes, setPanes] = useState<Pane[]>([newPane()]);
  const [focus, setFocus] = useState(0);
  const focusRef = useRef(0);
  focusRef.current = Math.min(focus, panes.length - 1);
  const pane = panes[focusRef.current];
  const activeId = pane.docId;
  const sel = pane.sel;
  const [layouts, setLayouts] = useState<(SheetLayout | null)[]>([null]);
  const layout = layouts[focusRef.current] ?? null;
  const [form, setForm] = useState<ReactNode>(null);
  const [log, setLog] = useState<LogEntry[]>([]);
  const logSeq = useRef(0);
  const [logOpen, setLogOpen] = useState(true);
  const [recording, setRecording] = useState<RecipeStepDTO[] | null>(null);
  const [recipes, setRecipes] = useState<RecipeDTO[] | null>(null);
  const [recipesOpen, setRecipesOpen] = useState(false);
  const [names, setNames] = useState<string[]>([]);
  /** Свои команды: подсказки в строке команд; номер меняется после правки в окне «Мои слова». */
  const [phrases, setPhrases] = useState<string[]>([]);
  const [phrasesVersion, setPhrasesVersion] = useState(0);
  const lastCommand = useRef('');
  /** Ключ за один запуск программы предлагаем один раз. */
  const aiOffered = useRef(false);
  const [settings, setSettings] = useState<Settings>(() => {
    try {
      return { showPlan: false, tips: true, ...JSON.parse(localStorage.getItem('settings') ?? '{}') };
    } catch {
      return { showPlan: false, tips: true };
    }
  });
  const cmdBar = useRef<CommandBarHandle>(null);
  /** Настройки ИИ (без ключа — его окно не видит). */
  const [ai, setAi] = useState<AiSettingsView | null>(null);
  useEffect(() => {
    window.api.ai
      ?.settings()
      .then(setAi)
      .catch(() => setAi(null));
  }, []);
  const [zoom, setZoom] = useState(1);
  const [theme, setTheme] = useState<'light' | 'dark'>(() => (localStorage.getItem('theme') === 'dark' ? 'dark' : 'light'));
  const [historyOpen, setHistoryOpen] = useState(true);
  const [hist, setHist] = useState<{ items: HistoryItem[]; undone: number }>({ items: [], undone: 0 });
  const [mark, setMark] = useState<Mark | null>(null);
  const [status, setStatus] = useState<Status>({ text: t('status.ready'), kind: 'info' });
  const [recoveries, setRecoveries] = useState(0);
  const [hint, setHint] = useState('');
  const [stats, setStats] = useState<Stats | null>(null);
  const [cell, setCell] = useState<CellInfo | null>(null);
  const [dialog, setDialog] = useState<{ spec: DialogSpec; resolve: (r: { value: string; checked: boolean }) => void } | null>(null);
  /** Открытое меню: по правой кнопке мыши (items не задан) или список под кнопкой «Данные». */
  const [ctx, setCtx] = useState<{ x: number; y: number; items?: (MenuItem | '-')[] } | null>(null);
  const [busy, setBusy] = useState(false);
  /** Команда ушла ИИ — в строке команд кнопка «Остановить». */
  const [aiRunning, setAiRunning] = useState(false);
  const [dragOver, setDragOver] = useState(false);
  const gridRefs = useRef<(GridHandle | null)[]>([]);
  /** Таблица панели в фокусе. */
  const grid = { get current() { return gridRefs.current[focusRef.current] ?? null; } };
  const skipOverwriteAsk = useRef(false);
  const savedPath = useRef<Record<string, string>>({});
  const allowClose = useRef(false);
  const closing = useRef(false);

  const doc = docs.find((d) => d.docId === activeId) ?? null;
  const sheetId = sheetOf(pane, doc ?? undefined);
  const sheetName = doc?.sheets.find((s) => s.id === sheetId)?.name ?? '';

  const patchPane = useCallback((i: number, p: Partial<Pane>) => setPanes((ps) => ps.map((x, k) => (k === i ? { ...x, ...p } : x))), []);
  const setSel = useCallback((s: Sel) => patchPane(focusRef.current, { sel: s }), [patchPane]);
  const setActiveId = useCallback((id: string | null) => patchPane(focusRef.current, newPane(id)), [patchPane]);
  const setSheet = useCallback((id: number) => patchPane(focusRef.current, { sheet: id, sel: cellSel(0, 0) }), [patchPane]);

  /** Окно меню «Данные»: показывает форму и ждёт результат. */
  const openForm = useCallback(
    <T,>(render: (done: (v: T | null) => void) => ReactNode) =>
      new Promise<T | null>((resolve) =>
        setForm(
          render((v) => {
            setForm(null);
            resolve(v);
            setTimeout(() => grid.current?.focus());
          }),
        ),
      ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [],
  );

  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    localStorage.setItem('theme', theme);
  }, [theme]);

  const ask = useCallback(
    (spec: DialogSpec) => new Promise<{ value: string; checked: boolean }>((resolve) => setDialog({ spec, resolve })),
    [],
  );

  const showError = useCallback((e: unknown) => {
    const text = e instanceof CoreError || e instanceof Error ? e.message : String(e);
    setStatus({ text, kind: 'error' });
  }, []);

  const updateDoc = useCallback((info: DocInfo) => {
    // Новый файл («в новый файл») добавляется вкладкой.
    setDocs((ds) => (ds.some((d) => d.docId === info.docId)
      ? ds.map((d) => (d.docId === info.docId && d.version <= info.version ? info : d))
      : [...ds, info]));
  }, []);

  /** Итог отмены/повтора: файл и связанный с ним второй файл (перенос между файлами). */
  const applyUndo = useCallback(
    ({ linked, ...info }: UndoResult) => {
      updateDoc(info);
      if (linked) updateDoc(linked);
    },
    [updateDoc],
  );

  // Раскладка листа каждой панели — при смене документа, листа или версии.
  const paneDocs = panes.map((p) => docs.find((d) => d.docId === p.docId));
  const paneKey = panes.map((p, i) => (paneDocs[i] ? `${p.docId}:${paneDocs[i]!.version}:${sheetOf(p, paneDocs[i])}` : '')).join('|');
  useEffect(() => {
    let alive = true;
    Promise.all(panes.map((p, i) => (paneDocs[i] ? core.layout(p.docId!, sheetOf(p, paneDocs[i])) : Promise.resolve(null)))).then(
      (ls) => alive && setLayouts(ls),
      showError,
    );
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [paneKey, showError]);

  // История — файла в фокусе.
  useEffect(() => {
    if (!doc) return;
    let alive = true;
    core.history(doc.docId).then((h) => alive && setHist(h), showError);
    return () => {
      alive = false;
    };
  }, [doc?.docId, doc?.version, showError]);

  // Строка формул и статистика выделения.
  useEffect(() => {
    if (!doc || !layout) {
      setCell(null);
      setStats(null);
      return;
    }
    const tm = setTimeout(() => {
      core.cellInfo(doc.docId, sheetId, sel.active.row, sel.active.col).then(setCell, showError);
      const rects = sel.ranges.map((r) => clampRect(r, Math.max(layout.rows, r.r1 + 1), Math.max(layout.cols, r.c1 + 1)));
      core.stats(doc.docId, sheetId, rects).then(setStats, showError);
    }, 80);
    return () => clearTimeout(tm);
  }, [doc?.docId, doc?.version, sheetId, sel, layout, showError]);

  useEffect(() => {
    window.api.setTitle(doc ? `${doc.dirty ? '● ' : ''}${doc.name} — ${t('app.title')}` : t('app.title'));
  }, [doc?.name, doc?.dirty]);

  // ───────── запись рецепта ─────────

  const recordingRef = useRef(false);
  recordingRef.current = recording !== null;
  const recordSteps = useCallback((r: ReportDTO) => {
    const steps = r.recipe.map((c, i) => ({ ...c, description: r.steps[i] ?? '' }));
    setRecording((cur) => (cur ? [...cur, ...steps] : cur));
  }, []);

  // Подсказки строки команд: заголовки, листы, рецепты.
  useEffect(() => {
    if (!doc || sheetId < 0) return;
    let alive = true;
    core.completions(doc.docId, sheetId).then((c) => {
      if (!alive) return;
      setNames([...c.columns, ...c.sheets, ...c.recipes]);
      setPhrases(c.phrases);
    }, () => undefined);
    return () => {
      alive = false;
    };
  }, [doc?.docId, doc?.version, sheetId, recipes, phrasesVersion]);

  // ───────── выполнение операций ─────────

  const run = useCallback(
    async (p: Planned | null, opts: { occupied?: { rect: Rect; to: { row: number; col: number } } } = {}) => {
      if (!p || !doc || busy) return false;
      let mergePolicy: 'ask' | 'expand' | 'unmerge' = 'ask';
      let askOverwrite = !skipOverwriteAsk.current || !!opts.occupied;
      setBusy(true);
      try {
        for (;;) {
          const r = await core.execute(doc.docId, { label: p.label, calls: p.calls, mergePolicy, askOverwrite });
          if (r.ok) {
            updateDoc(r.doc);
            if (p.sel) setSel(p.sel);
            recordSteps(r.report);
            setStatus({ text: reportText(r.report), kind: 'info' });
            return true;
          }
          if ('confirm' in r) {
            if (opts.occupied) {
              // Обычное перетаскивание на занятое место.
              const a = await ask({
                title: t('dlg.occupied.title'),
                message: t('dlg.occupied.text', { n: r.confirm.overwritten }),
                buttons: [
                  { label: t('dlg.occupied.replace'), value: 'replace', primary: true },
                  { label: t('dlg.occupied.shift'), value: 'shift' },
                  { label: t('dlg.occupied.swap'), value: 'swap' },
                  { label: t('dlg.cancel'), value: 'cancel' },
                ],
                cancel: 'cancel',
              });
              if (a.value === 'cancel') return false;
              if (a.value === 'shift') {
                p = planShiftInsert(sheetName, opts.occupied.rect, opts.occupied.to);
              } else if (a.value === 'swap') {
                p = planDrop({ kind: 'range', rect: opts.occupied.rect, to: opts.occupied.to, mods: { shift: false, ctrl: false, alt: true } }, sheetName, layout!.rows, layout!.cols)!;
              }
              askOverwrite = false;
              opts = {};
              continue;
            }
            const a = await ask({
              title: t('dlg.overwrite.title'),
              message: t('dlg.overwrite.text', { n: r.confirm.overwritten }),
              checkbox: t('dlg.overwrite.dontAsk'),
              buttons: [
                { label: t('dlg.overwrite.ok'), value: 'ok', primary: true },
                { label: t('dlg.cancel'), value: 'cancel' },
              ],
              cancel: 'cancel',
            });
            if (a.value !== 'ok') return false;
            if (a.checked) skipOverwriteAsk.current = true;
            askOverwrite = false;
            continue;
          }
          if (r.error.code === 'mergeSplit' && r.error.options) {
            const a = await ask({
              title: t('dlg.merge.title'),
              message: r.error.message,
              buttons: r.error.options.map((o, i) => ({ label: o.label, value: o.value, primary: i === 1 })),
              cancel: 'cancel',
            });
            if (a.value === 'cancel') return false;
            mergePolicy = a.value as 'expand' | 'unmerge';
            continue;
          }
          setStatus({ text: r.error.message, kind: 'error' });
          return false;
        }
      } catch (e) {
        showError(e);
        return false;
      } finally {
        setBusy(false);
        grid.current?.focus();
      }
    },
    [doc, busy, ask, updateDoc, sheetName, layout, showError],
  );

  /** Перенос между файлами или листами (сервис transfer); те же вопросы, что и у обычных действий. */
  const runTransfer = useCallback(
    async (o: Omit<TransferOptions, 'askOverwrite'>, sel2?: Sel) => {
      if (busy) return false;
      let askOverwrite = !skipOverwriteAsk.current;
      setBusy(true);
      try {
        for (;;) {
          const r = await core.transfer({ ...o, askOverwrite });
          if (r.ok) {
            for (const d of r.docs) updateDoc(d);
            if (sel2) setSel(sel2);
            const note = recordingRef.current && !r.report.recipe.length ? ` · ${t('status.transferNotRecorded')}` : '';
            setStatus({ text: reportText(r.report) + note, kind: 'info' });
            return true;
          }
          if ('confirm' in r) {
            const a = await ask({
              title: t('dlg.overwrite.title'),
              message: t('dlg.overwrite.text', { n: r.confirm.overwritten }),
              checkbox: t('dlg.overwrite.dontAsk'),
              buttons: [
                { label: t('dlg.overwrite.ok'), value: 'ok', primary: true },
                { label: t('dlg.cancel'), value: 'cancel' },
              ],
              cancel: 'cancel',
            });
            if (a.value !== 'ok') return false;
            if (a.checked) skipOverwriteAsk.current = true;
            askOverwrite = false;
            continue;
          }
          setStatus({ text: r.error.message, kind: 'error' });
          return false;
        }
      } catch (e) {
        showError(e);
        return false;
      } finally {
        setBusy(false);
        grid.current?.focus();
      }
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [busy, ask, updateDoc, setSel, showError],
  );

  /** Перенос значений по ключу (сервис keyTransfer): те же вопросы о затирании, что и у обычных действий. */
  const runKeyTransfer = useCallback(
    async (o: Omit<KeyTransferOptions, 'askOverwrite'>) => {
      if (busy) return false;
      let askOverwrite = !skipOverwriteAsk.current;
      const requestId=crypto.randomUUID();
      setBusy(true);
      try {
        for (;;) {
          const r = await core.keyTransfer({ ...o, askOverwrite, requestId });
          if (r.ok) {
            if (o.from.docId === o.to.docId) recordSteps(r.report);
            for (const d of r.docs) updateDoc(d);
            const note = recordingRef.current ? ` · ${t('status.transferNotRecorded')}` : '';
            setStatus({ text: reportText(r.report) + note, kind: 'info' });
            return true;
          }
          if ('confirm' in r) {
            const a = await ask({
              title: t('dlg.overwrite.title'),
              message: t('dlg.overwrite.text', { n: r.confirm.overwritten }),
              checkbox: t('dlg.overwrite.dontAsk'),
              buttons: [
                { label: t('dlg.overwrite.ok'), value: 'ok', primary: true },
                { label: t('dlg.cancel'), value: 'cancel' },
              ],
              cancel: 'cancel',
            });
            if (a.value !== 'ok') return false;
            if (a.checked) skipOverwriteAsk.current = true;
            askOverwrite = false;
            continue;
          }
          setStatus({ text: r.error.message, kind: 'error' });
          return false;
        }
      } catch (e) {
        showError(e);
        return false;
      } finally {
        setBusy(false);
        grid.current?.focus();
      }
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [busy, ask, updateDoc, showError],
  );

  // ───────── команды обычными словами ─────────

  /**
   * Команда из строки команд (или рецепт). Выполняется сразу; спрашиваем только при настоящей
   * неоднозначности столбца — один вопрос с вариантами — и, если включено, показываем план.
   */
  const chooseCells = useCallback(async (numeric=false) => {
    if (!doc || !layout) return false;
    const options = (ids:string[]) => ids.map(value=>({value,label:t(`select.${value}`)}));
    const v = await openForm<FormValues>(done=><FormDialog testId="selective" title={t('cmd.selective')}
      text={t('select.text')} okLabel={t('dlg.key.ok')} columns={columnChoices(layout)}
      headersOf={async()=>layout.headers}
      fields={[
        {id:'kind',kind:'choice',label:t('select.kind'),options:options(['filled','number','textOnly','date','formula','result','style','blankStyle','all']),initial:numeric?'number':'filled'},
        {id:'destination',kind:'choice',label:t('select.destination'),options:options(['address','row','column','cell','cycle'])},
        {id:'to',kind:'text',label:t('select.to'),optional:true,placeholder:'F10'},
        {id:'visible',kind:'check',label:t('select.visible')},
        {id:'keepStyle',kind:'check',label:t('select.keepStyle'),initial:numeric}
      ]} onDone={done}/>);
    if(!v) return false;
    const ranges=sel.ranges.map(r=>rangeRef(sheetName,clampRect(r,Math.max(layout.rows,1),Math.max(layout.cols,1))));
    return run({label:t('cmd.selective'),calls:[{op:'selectiveMove',params:{...v,kind:v.kind==='textOnly'?'text':v.kind,ranges,sheet:sheetName,to:v.to||undefined}}]});
  },[doc,layout,sel,sheetName,run,openForm]);

  const workshop = useCallback(async (purpose: 'transferByKey' | 'stock' | 'reconcile' | 'lastReport',
    init?: Extract<CommandResult,{kind:'workshop'}>) => {
    if (!doc) return false;
    if (purpose === 'lastReport') {
      const v = await openForm<FormValues>((done) => (
        <FormDialog
          testId="last-report"
          title={t('cmd.lastReport')}
          text={t('recon.resultText')}
          okLabel={t('recon.saveResult')}
          fields={[{ id: 'filter', kind: 'choice', label: t('recon.filter'), options: reportFilterOptions() }]}
          columns={[]}
          headersOf={async () => []}
          onDone={done}
        />
      ));
      if (!v) return false;
      const path = await window.api.saveDialog(t('recon.resultFile'));
      if (!path) return false;
      await core.exportKeyReport(null, path, v.filter as ReportFilter);
      setStatus({ text: t('recon.saved'), kind:'info' });
      return true;
    }
    const options = await openForm<KeyDialogResult>(done => (
      <KeyTransferDialog docs={docs} purpose={init?.preset?.stock?'stock':purpose} preset={init?.preset}
        current={init?.to ?? {docId:doc.docId, sheet:sheetId}} initialFrom={init?.from} initialFilter={init?.filter}
        headersOf={async (id,sheet) => {
          const l = await core.layout(id, sheet);
          return Array.from({ length:l.cols }, (_,c) => l.hasHeader ? l.headers[c] ?? '' : '');
        }}
        preview={o => core.keyPreview({...o, label:''})} onDone={done}/>
    ));
    if (!options) return purpose === 'reconcile';
    return runKeyTransfer({...options, label:t(purpose === 'stock' ? 'op.stock.title' : 'op.transferByKey.title')});
  }, [doc,docs,sheetId,openForm,runKeyTransfer]);

  /** Окно ключа OpenRouter. Возвращает свежие настройки, если ИИ подключён. */
  const connectAi = useCallback(
    async (reason: ConnectReason): Promise<AiSettingsView | null> => {
      const view = await window.api.ai.settings();
      const r = await openForm<{ view?: AiSettingsView; message?: string; never?: boolean }>((done) => <AiConnectDialog view={view} reason={reason} onDone={done} />);
      if (r?.never) {
        setSettings((s) => {
          const next = { ...s, offerAi: false };
          localStorage.setItem('settings', JSON.stringify(next));
          return next;
        });
      }
      if (!r?.view) return null;
      setAi(r.view);
      setStatus({ text: t('status.aiConnected', { message: r.message ?? '' }), kind: 'info' });
      return r.view;
    },
    [openForm],
  );

  const runCommand = useCallback(
    async (typed: string, first?: () => Promise<CommandResult>): Promise<boolean> => {
      if (!doc || busy) return false;
      const d = doc;
      // «Повтори», «ещё раз» — прошлая команда этого сеанса.
      const again = !first && isRepeat(typed);
      if (again && !lastCommand.current) {
        setStatus({ text: t('status.nothingToRepeat'), kind: 'hint' });
        return false;
      }
      const text = again ? lastCommand.current : typed;
      let by: CommandBy = first ? 'recipe' : 'builtin';
      let usage: AiUsage | undefined;
      const addLog = (e: Omit<LogEntry, 'id' | 'time' | 'docId' | 'by' | 'text'> & {docId?:string}) =>
        setLog((l) => [{ ...e, id: ++logSeq.current, time: new Date().toISOString(), docId: e.docId ?? d.docId, by, text, ai: usage }, ...l].slice(0, 200));
      const exec = async (calls: OpCallDTO[]): Promise<CommandResult> => {
        const r = await core.execute(d.docId, { label: text, calls, mergePolicy: 'expand', askOverwrite: false });
        if (r.ok) return { ok: true, report: r.report, doc: r.doc, by, ai: usage };
        return { ok: false, kind: 'error', error: 'error' in r ? r.error : { message: '' }, calls };
      };
      setBusy(true);
      try {
        const selection = sel.ranges.at(-1);
        let r = first ? await first() : await core.command(d.docId, { sheet: sheetId, text, plan: settings.showPlan, selection, requestId:crypto.randomUUID() });
        if (!r.ok && r.kind === 'ui') {
          const cmd = r.cmd;
          // Действие выполняется после того, как строка команд освободится.
          setTimeout(() => commandRef.current(cmd));
          if (enabledRef.current[cmd] !== false) return true;
          setStatus({ text: t('status.notNow'), kind: 'hint' });
          return false;
        }
        if (!r.ok && r.kind === 'info') {
          setPhrasesVersion((v) => v + 1);
          by = 'phrase';
          addLog({ ok: true, steps: [r.message], notes: [] });
          setStatus({ text: r.message, kind: 'info' });
          return true;
        }
        if (!first) lastCommand.current = text;
        if (!r.ok && r.kind === 'workshop') {
          if (r.action === 'selective') return await chooseCells(true);
          return await workshop(r.action, r);
        }
        // Встроенный разборщик не понял команду (или понял, но такого столбца нет и похожих тоже),
        // ИИ включён — команда сразу уходит ИИ: он сопоставит «Количества» с «Кол-во».
        let hint = '';
        const toAi = !r.ok && (r.kind === 'unknown' || (r.kind === 'error' && r.error.code === 'columnNotFound'));
        let aiNow = ai;
        const unknown = !first && toAi;
        // Нет ключа — показываем, куда его вписать; после подключения команда выполнится сама.
        if (unknown && aiNow && !aiNow.hasKey && !aiOffered.current && settings.offerAi !== false) {
          aiOffered.current = true;
          aiNow = (await connectAi({ kind: 'command', text })) ?? aiNow;
        }
        if (!first && toAi && aiNow?.enabled && !r.ok) {
          hint = r.kind === 'unknown' ? r.message : r.kind === 'error' ? r.error.message : '';
          by = 'ai';
          // Свои слова в команде уже заменены на понятные — ИИ получает готовый текст.
          const request = { docId: d.docId, sheet: sheetId, text: (r.kind === 'unknown' && r.text) || text, selection, plan: settings.showPlan };
          const askAi = async () => {
            setAiRunning(true);
            try {
              return await window.api.ai.command(request);
            } finally {
              setAiRunning(false);
            }
          };
          r = await askAi();
          // Ключ отозван или удалён: даём ввести новый и повторяем ту же команду.
          if (!r.ok && r.kind === 'ai' && (r.code === 'badKey' || r.code === 'noKey') && (await connectAi({ kind: 'key' }))) r = await askAi();
          if ('ai' in r && r.ai) usage = r.ai;
          // Нет сети, ключа, денег… — подсказываем встроенные команды, они работают всегда.
          if (!r.ok && r.kind === 'ai' && r.code && !NO_HINT.has(r.code)) r = { ...r, message: `${r.message}. ${hint}` };
        }
        for (let guard = 0; guard < 5 && !r.ok; guard++) {
          if (r.kind === 'plan') {
            by = r.by;
            const a = await ask({
              title: t('dlg.plan.title'),
              message: t('dlg.plan.text', { text }),
              list: r.steps,
              buttons: [
                { label: t('dlg.plan.run'), value: 'run', primary: true },
                { label: t('dlg.cancel'), value: 'cancel' },
              ],
              cancel: 'cancel',
            });
            if (a.value !== 'run') {
              setStatus({ text: t('log.cancelled'), kind: 'info' });
              return false;
            }
            if (r.transfer) {
              // План переноса между файлами: выполняется тем же путём, что и сама команда.
              const tr = await core.keyTransfer({ ...r.transfer, askOverwrite: false });
              r = tr.ok
                ? { ok: true, report: tr.report, doc: tr.docs[0], docs: tr.docs.slice(1), by }
                : { ok: false, kind: 'error', error: 'error' in tr ? tr.error : { message: '' } };
            } else r = await exec(r.calls);
            continue;
          }
          const err = r.kind === 'error' ? r.error : null;
          if (r.kind === 'error' && r.calls && err?.options?.length && (err.code === 'ambiguousColumn' || err.code === 'columnNotFoundSimilar')) {
            const CANCEL = '\u0000cancel';
            const a = await ask({
              title: t('dlg.clarify.title'),
              message: err.message,
              buttons: [...err.options.map((o, i) => ({ label: o.label, value: o.value, primary: i === 0 })), { label: t('dlg.cancel'), value: CANCEL }],
              cancel: CANCEL,
            });
            if (a.value === CANCEL) {
              setStatus({ text: t('log.cancelled'), kind: 'info' });
              return false;
            }
            r = await exec(replaceColumn(r.calls, String(err.params?.name ?? ''), a.value));
            continue;
          }
          break;
        }
        if (r.ok) {
          by = r.by;
          updateDoc(r.doc);
          if(r.doc.docId!==d.docId) setActiveId(r.doc.docId);
          for (const other of r.docs ?? []) updateDoc(other);
          recordSteps(r.report);
          const h = await core.history(r.doc.docId);
          addLog({
            ok: true, docId:r.doc.docId,
            steps: r.report.steps,
            notes: r.report.notes,
            histIndex: h.items.length - h.undone - 1,
            recipe: r.report.recipe.map((c, i) => ({ ...c, description: r.report.steps[i] ?? '' })),
          });
          setStatus({ text: reportText(r.report), kind: 'info' });
          return true;
        }
        const message = r.kind === 'unknown' || r.kind === 'ai' ? r.message : r.kind === 'error' ? r.error.message : '';
        addLog({ ok: false, steps: [], notes: [], error: t('log.failed', { error: message }), unknown });
        setStatus({ text: message, kind: 'error' });
        return false;
      } catch (e) {
        showError(e);
        return false;
      } finally {
        setBusy(false);
      }
    },
    [connectAi, settings.offerAi, chooseCells, setActiveId, workshop, doc, busy, sheetId, sel, settings.showPlan, ai, ask, updateDoc, recordSteps, showError],
  );

  /** Фраза, которую понял ИИ: дальше она выполняется готовыми шагами, без интернета. */
  const learnPhrase = useCallback(
    async (e: LogEntry) => {
      try {
        await core.savePhrase({ phrase: e.text, kind: 'command', command: '', steps: e.recipe });
        setPhrasesVersion((v) => v + 1);
        setLog((l) => l.map((x) => (x.id === e.id ? { ...x, learned: true } : x)));
        setStatus({ text: t('status.phraseSaved', { name: e.text }), kind: 'info' });
      } catch (err) {
        showError(err);
      }
    },
    [showError],
  );

  /** Сохранить рецепт: спросить название и записать. */
  const saveRecipeAs = useCallback(
    async (steps: RecipeStepDTO[], suggested = '') => {
      const existing = (await core.listRecipes()).map((r) => r.name.toLowerCase());
      const name = await openForm<string>((done) => (
        <InputDialog
          title={t('dlg.recipeName.title')}
          text={t('dlg.recipeName.text')}
          initial={suggested}
          validate={(v) => (existing.includes(v.trim().toLowerCase()) ? t('dlg.recipeName.exists') : null)}
          warnOnly
          testId="recipe-name"
          onDone={done}
        />
      ));
      if (!name) return;
      try {
        setRecipes(await core.saveRecipe({ name, created: new Date().toISOString(), steps }));
        setStatus({ text: t('status.recipeSaved', { name, n: steps.length }), kind: 'info' });
      } catch (e) {
        showError(e);
      }
    },
    [openForm, showError],
  );

  // ───────── файлы ─────────

  const openPath = useCallback(
    async (path: string) => {
      setStatus({ text: t('status.opening', { name: path.split(/[\\/]/).pop()! }), kind: 'info' });
      try {
        const d = await core.open(path);
        setDocs((ds) => [...ds, d]);
        setActiveId(d.docId);
        setStatus({ text: [t('status.opened', { name: d.name }), ...d.notes].join(' · '), kind: 'info' });
        if (d.losses.length) {
          await ask({
            title: t('dlg.losses.title'),
            message: t('io.lossWarning', { items: d.losses.join(', ') }),
            buttons: [{ label: t('dlg.ok'), value: 'ok', primary: true }],
            cancel: 'ok',
          });
        }
      } catch (e) {
        showError(e);
      }
    },
    [ask, showError, setActiveId],
  );

  useEffect(() => {
    core.recoveryList().then((items) => setRecoveries(items.length), showError);
  }, [showError]);

  const showRecovery = useCallback(async () => {
    try {
      const items = await core.recoveryList();
      setRecoveries(items.length);
      if (!items.length) {
        setStatus({ text: t('status.recoveryEmpty'), kind: 'info' });
        return;
      }
      const ids = await openForm<string[]>((done) => <RecoveryDialog items={items} onDone={done} />);
      if (!ids) return;
      let restored = 0;
      let failure: unknown;
      for (const id of ids) {
        try {
          const d = await core.restoreRecovery(id);
          updateDoc(d);
          setActiveId(d.docId);
          restored++;
        } catch (error) {
          failure = error;
        }
      }
      setRecoveries((await core.recoveryList()).length);
      if (failure) showError(failure);
      else setStatus({ text: t('status.recovered', { n: restored }), kind: 'info' });
    } catch (error) {
      showError(error);
    }
  }, [openForm, setActiveId, showError, updateDoc]);

  const saveTo = useCallback(
    async (d: DocInfo, path: string): Promise<boolean> => {
      if (d.losses.length && path.toLowerCase() === d.path.toLowerCase()) {
        const a = await ask({
          title: t('dlg.saveLoss.title'),
          message: t('dlg.saveLoss.text', { items: d.losses.join(', ') }),
          buttons: [
            { label: t('dlg.saveLoss.newFile'), value: 'new', primary: true },
            { label: t('dlg.saveLoss.overwrite'), value: 'overwrite' },
            { label: t('dlg.cancel'), value: 'cancel' },
          ],
          cancel: 'cancel',
        });
        if (a.value === 'cancel') return false;
        if (a.value === 'new') {
          const p = await window.api.saveDialog(await core.suggestSavePath(d.docId));
          if (!p) return false;
          path = p;
        }
      }
      try {
        const saved = await core.save(d.docId, path);
        updateDoc(saved);
        savedPath.current[d.docId] = path;
        setStatus({ text: t(saved.dirty ? 'status.savePending' : 'status.saved', { path }), kind: 'info' });
        return !saved.dirty;
      } catch (e) {
        showError(e);
        return false;
      }
    },
    [ask, updateDoc, showError],
  );

  const saveAs = useCallback(
    async (d: DocInfo) => {
      const p = await window.api.saveDialog(savedPath.current[d.docId] ?? (await core.suggestSavePath(d.docId)));
      return p ? saveTo(d, p) : false;
    },
    [saveTo],
  );

  const save = useCallback(
    async (d: DocInfo) => (savedPath.current[d.docId] ? saveTo(d, savedPath.current[d.docId]) : saveAs(d)),
    [saveTo, saveAs],
  );

  /** Несохранённые изменения: «Сохранить», «Не сохранять», «Отмена». */
  const confirmDiscard = useCallback(
    async (d: DocInfo): Promise<boolean> => {
      if (!d.dirty) return true;
      const a = await ask({
        title: t('dlg.unsaved.title'),
        message: t('dlg.unsaved.text', { name: d.name }),
        buttons: [
          { label: t('dlg.unsaved.save'), value: 'save', primary: true },
          { label: t('dlg.unsaved.discard'), value: 'discard' },
          { label: t('dlg.cancel'), value: 'cancel' },
        ],
        cancel: 'cancel',
      });
      if (a.value === 'cancel') return false;
      if (a.value === 'save') return save(d);
      return true;
    },
    [ask, save],
  );

  const closeDoc = useCallback(
    async (id: string) => {
      const d = docs.find((x) => x.docId === id);
      if (!d || !(await confirmDiscard(d))) return;
      await core.close(id);
      const rest = docs.filter((x) => x.docId !== id);
      setDocs(rest);
      setPanes((ps) => ps.map((p) => (p.docId === id ? newPane(rest.at(-1)?.docId ?? null) : p)));
      if (mark?.docId === id) setMark(null);
    },
    [docs, mark, confirmDiscard],
  );

  // Закрытие окна при несохранённых изменениях.
  useEffect(() => {
    const h = (e: BeforeUnloadEvent) => {
      if (allowClose.current || !docs.length) return;
      e.preventDefault();
      e.returnValue = '';
      if (closing.current) return;
      closing.current = true;
      (async () => {
        try {
          for (const d of docs) if (!(await confirmDiscard(d))) return;
          for (const d of docs) await core.close(d.docId);
          allowClose.current = true;
          window.close();
        } catch (error) {
          showError(error);
        } finally {
          closing.current = false;
        }
      })();
    };
    window.addEventListener('beforeunload', h);
    return () => window.removeEventListener('beforeunload', h);
  }, [docs, confirmDiscard, showError]);

  // ───────── команды ─────────

  const moveSel = useCallback(
    (row: number, col: number, extend: boolean) => {
      row = Math.max(0, Math.min(row, MAX_ROW));
      col = Math.max(0, Math.min(col, MAX_COL));
      if (extend) {
        const a = sel.anchor;
        setSel({ kind: 'cells', ranges: [{ r1: Math.min(a.row, row), c1: Math.min(a.col, col), r2: Math.max(a.row, row), c2: Math.max(a.col, col) }], active: sel.active, anchor: a });
        // Видимым держим «двигающийся» угол.
      } else setSel(cellSel(row, col));
      grid.current?.scrollToCell(row, col);
    },
    [sel],
  );

  // Соседняя панель: есть ли куда отправлять выделенное.
  const otherIdx = panes.length > 1 ? 1 - focusRef.current : -1;
  const otherPane = otherIdx >= 0 ? panes[otherIdx] : null;
  const otherDoc = otherPane ? docs.find((d) => d.docId === otherPane.docId) : undefined;
  const otherSheet = otherPane ? sheetOf(otherPane, otherDoc) : -1;
  const canSend = !!doc && !!otherDoc && !(otherDoc.docId === doc.docId && otherSheet === sheetId);

  const enabled = useMemo(() => {
    const has = !!doc;
    const twoEqual =
      sel.ranges.length === 2 &&
      sel.ranges[0].r2 - sel.ranges[0].r1 === sel.ranges[1].r2 - sel.ranges[1].r1 &&
      sel.ranges[0].c2 - sel.ranges[0].c1 === sel.ranges[1].c2 - sel.ranges[1].c1;
    return {
      save: has,
      saveAs: has,
      closeDoc: has,
      undo: !!doc?.canUndo,
      redo: !!doc?.canRedo,
      cut: has,
      copy: has,
      paste: has && !!mark,
      pasteShift: has && mark?.mode === 'cut',
      cancelCut: !!mark,
      selectAll: has,
      rowsUp: has && sel.kind !== 'cols',
      rowsDown: has && sel.kind !== 'cols',
      colsLeft: has && sel.kind !== 'rows',
      colsRight: has && sel.kind !== 'rows',
      toStart: has,
      toEnd: has,
      swap: has && twoEqual,
      sheetLeft: has && doc!.sheets.length > 1,
      sheetRight: has && doc!.sheets.length > 1,
      columnOrder: has && (layout?.cols ?? 0) > 1,
      rowOrder: has && (layout?.rows ?? 0) > 1,
      moveByCondition: has && (layout?.rows ?? 0) > 1,
      moveDuplicates: has && (layout?.rows ?? 0) > 1,
      moveBlankRows: has && (layout?.rows ?? 0) > 1,
      moveRowsToSheet: has && (layout?.rows ?? 0) > 1,
      splitByCount: has && (layout?.rows ?? 0) > 1,
      fillDown: has && (layout?.rows ?? 0) > 1,
      selective: has,
      lastReport: has,
      stock: has && (doc!.sheets.length > 1 || docs.length > 1),
      reconcile: has && (doc!.sheets.length > 1 || docs.length > 1),
      transferByKey: has && (doc!.sheets.length > 1 || docs.length > 1),
      moveValues: has && (layout?.cols ?? 0) > 1,
      moveByList: has && doc!.sheets.length > 1,
      orderLike: has && doc!.sheets.length > 1,
      appendRows: has && doc!.sheets.length > 1,
      groupRows: has && (layout?.rows ?? 0) > 1,
      splitSheets: has && (layout?.rows ?? 0) > 1,
      packColumn: has && (layout?.rows ?? 0) > 1,
      transpose: has,
      moveByAddress: has,
      sheetToFile: has && docs.length > 1,
      sendToOther: has && canSend,
      copyToOther: has && canSend,
      splitView: docs.length > 0,
      commandBar: has,
      templates: has,
      ...Object.fromEntries(Object.keys(TEMPLATE_COMMANDS).map((cmd) => [cmd, has])),
      collectSheets: has && doc!.sheets.length > 1,
      recordRecipe: has || recording !== null,
      switchPane: panes.length > 1,
    } as Record<string, boolean>;
  }, [doc, sel, mark, layout, docs.length, panes.length, canSend, recording]);

  const enabledRef = useRef(enabled);
  enabledRef.current = enabled;
  useEffect(() => {
    window.api.setMenuState(enabled);
  }, [enabled]);

  /** Столбцы, листы и выделение текущей таблицы — для полей заготовок. */
  const templateEnv = (): TemplateEnv => {
    const rowsN = Math.max(layout?.rows ?? 1, 1);
    const colsN = Math.max(layout?.cols ?? 1, 1);
    const headers = layout?.hasHeader ? layout.headers : [];
    const same = (h: string) => headers.filter((x) => x.toLowerCase() === h.toLowerCase()).length > 1;
    // Без названия или с повторяющимся названием — строгой буквой.
    const columns = Array.from({ length: colsN }, (_, c) => (headers[c] && !same(headers[c]) ? headers[c] : `#${colToLetters(c)}`));
    const r = clampRect(sel.ranges.at(-1)!, rowsN, colsN);
    const firstRow = Math.min(Math.max(r.r1 + 1, layout?.hasHeader ? 2 : 1), rowsN);
    const lastRow = Math.max(r.r2 + 1, firstRow);
    return {
      columns,
      sheet: sheetName,
      sheets: doc?.sheets.map((s) => s.name) ?? [],
      files: docs.filter((x) => x.docId !== doc?.docId).map((x) => x.name),
      rows: firstRow === lastRow ? `${firstRow}` : `${firstRow}-${lastRow}`,
      range: rangeRef('', r).split('!').at(-1)!,
      selectedColumns: sel.kind === 'cols' ? selCols(sel, colsN).map((c) => columns[c]) : [],
    };
  };

  /** Что сделает команда, без изменения таблицы. */
  const explain = async (text: string): Promise<{ ok: boolean; text: string }> => {
    if (!doc) return { ok: true, text: '' };
    if (teaching(text)) return { ok: false, text: t('dlg.phrases.checkTeach') };
    if (/\{[^{}]+\}/.test(text)) return { ok: true, text: t('dlg.phrases.checkSlots') };
    const r = await core.command(doc.docId, { sheet: sheetId, text, plan: true, selection: sel.ranges.at(-1) });
    if (r.ok) return { ok: true, text: r.report.steps.join('; ') };
    switch (r.kind) {
      case 'plan':
        return { ok: true, text: t('dlg.phrases.checkOk', { steps: r.steps.join('; ') }) };
      case 'ui':
        return { ok: true, text: t('dlg.phrases.checkUi') };
      case 'workshop':
        return { ok: true, text: t('dlg.phrases.checkWindow') };
      case 'error':
        return { ok: false, text: r.error.message };
      default:
        return { ok: false, text: t('dlg.phrases.checkAi') };
    }
  };

  const openTemplates = async (start?: string) => {
    const r = await openForm<TemplateResult>((done) => <TemplatesDialog start={start} env={templateEnv()} explain={explain} onDone={done} />);
    if (!r) return;
    if (r.action === 'run') await runCommand(r.text);
    else if (r.action === 'insert') cmdBar.current?.insert(r.text);
    else await openPhrases({ phrase: '', kind: 'command', command: r.text });
  };

  const openPhrases = async (draft?: PhraseDraft) => {
    let list: Awaited<ReturnType<typeof core.listPhrases>> = [];
    let problem = '';
    try {
      list = await core.listPhrases();
    } catch (e) {
      problem = e instanceof Error ? e.message : String(e);
    }
    const next = await openForm<'templates'>((done) => <PhrasesDialog initial={list} problem={problem} draft={draft} canPick={!!doc} explain={explain} onDone={done} />);
    setPhrasesVersion((v) => v + 1);
    if (next === 'templates') await openTemplates();
  };

  const command = useCallback(
    async (cmd: string) => {
      setCtx(null);
      if (enabled[cmd] === false) return;
      const rowsN = layout?.rows ?? 0;
      const colsN = layout?.cols ?? 0;
      /** Заголовки столбцов листа (пустые — для столбцов без названия). */
      const headersOfSheet = async (docId: string, sheet: number) => {
        const l = await core.layout(docId, sheet);
        return Array.from({ length: l.cols }, (_, c) => (l.hasHeader ? l.headers[c] ?? '' : ''));
      };
      const headersOfCurrent = (name: string) => {
        const id = doc?.sheets.find((x) => x.name === name)?.id;
        return id === undefined || !doc ? Promise.resolve<string[]>([]) : headersOfSheet(doc.docId, id);
      };
      /** Столбец текущего листа для операции, которая ищет тот же столбец и в другом листе: название, а не буква. */
      const colName = (ref: string) => {
        const c = lettersToCol(ref.slice(1));
        return layout?.hasHeader && layout.headers[c] ? layout.headers[c] : ref;
      };
      switch (cmd) {
        case 'open': {
          const paths = await window.api.openDialog();
          for (const p of paths ?? []) await openPath(p);
          return;
        }
        case 'save':
          if (doc) await save(doc);
          return;
        case 'saveAs':
          if (doc) await saveAs(doc);
          return;
        case 'closeDoc':
          if (doc) await closeDoc(doc.docId);
          return;
        case 'undo':
        case 'redo': {
          if (!doc) return;
          const last = cmd === 'undo' ? hist.items[hist.items.length - hist.undone - 1] : hist.items[hist.items.length - hist.undone];
          try {
            applyUndo(await (cmd === 'undo' ? core.undo(doc.docId) : core.redo(doc.docId)));
          } catch (e) {
            showError(e);
            return;
          }
          if (last) setStatus({ text: t(cmd === 'undo' ? 'status.undone' : 'status.redone', { what: last.label || last.steps.join('; ') }), kind: 'info' });
          return;
        }
        case 'cut':
        case 'copy':
          if (!doc) return;
          setMark({ docId: doc.docId, sheet: sheetId, sheetName, sel, mode: cmd });
          setStatus({ text: t(cmd === 'cut' ? 'status.cutHint' : 'status.copyHint'), kind: 'hint' });
          return;
        case 'paste':
        case 'pasteShift': {
          if (!doc || !mark || !layout) return;
          if (mark.docId !== doc.docId) {
            // Из другого файла (обычно — из соседней панели).
            const src = docs.find((d) => d.docId === mark.docId);
            const ss = src?.sheets.find((x) => x.id === mark.sheet);
            if (!src || !ss) {
              setMark(null);
              return;
            }
            const shift = cmd === 'pasteShift';
            const { from, to } = transferSpec(mark.sel, src.docId, ss, shift ? 'insert' : 'cells', sel.active);
            const ok = await runTransfer({
              from,
              to: { ...to, docId: doc.docId, sheet: sheetId },
              copy: mark.mode === 'copy',
              label: t(mark.mode === 'copy' ? 'action.transferCopy' : 'action.transfer', { from: src.name, to: doc.name }),
            });
            if (ok && mark.mode === 'cut') setMark(null);
            return;
          }
          const p = planPaste(mark, sheetName, sel.active, cmd === 'pasteShift', rowsN, colsN);
          if (await run(p)) if (mark.mode === 'cut') setMark(null);
          return;
        }
        case 'cancelCut':
          setMark(null);
          setStatus({ text: t('status.ready'), kind: 'info' });
          return;
        case 'selectAll':
          setSel({ kind: 'cells', ranges: [{ r1: 0, c1: 0, r2: MAX_ROW, c2: MAX_COL }], active: sel.active, anchor: { row: 0, col: 0 } });
          return;
        case 'rowsUp':
        case 'rowsDown':
          await run(planRows(selRows(sel, rowsN), cmd === 'rowsUp' ? 'up' : 'down', rowsN, layout?.hasHeader ? 1 : 0));
          return;
        case 'colsLeft':
        case 'colsRight':
          await run(planCols(selCols(sel, colsN), cmd === 'colsLeft' ? 'left' : 'right', colsN));
          return;
        case 'toStart':
        case 'toEnd': {
          const dir = cmd === 'toStart' ? 'start' : 'end';
          if (sel.kind === 'cols') await run(planCols(selCols(sel, colsN), dir, colsN));
          else await run(planRows(selRows(sel, rowsN), dir, rowsN, layout?.hasHeader ? 1 : 0));
          return;
        }
        case 'swap': {
          const [a, b] = sel.ranges.map((r) => clampRect(r, Math.max(rowsN, r.r2 + 1), Math.max(colsN, r.c2 + 1)));
          await run({
            label: t('action.swapShort'),
            calls: [{ op: 'swapRanges', params: { a: rangeRef(sheetName, a), b: rangeRef(sheetName, b) } }],
          });
          return;
        }
        case 'sheetLeft':
        case 'sheetRight': {
          if (!doc) return;
          const pos = doc.sheets.findIndex((s) => s.id === sheetId) + 1 + (cmd === 'sheetLeft' ? -1 : 1);
          if (pos < 1 || pos > doc.sheets.length) return;
          await run({ label: t(`cmd.${cmd}`), calls: [{ op: 'moveSheet', params: { sheet: sheetName, position: pos } }] });
          return;
        }
        case 'commandBar':
          cmdBar.current?.focus();
          return;
        case 'commandHelp': {
          const ex = await openForm<string>((done) => <CommandHelpDialog onDone={done} />);
          if (ex) cmdBar.current?.insert(ex);
          return;
        }
        case 'templates':
          await openTemplates();
          return;
        case 'topRows':
        case 'everyNth':
        case 'rowsByText':
        case 'columnsToSheet':
        case 'blankColumns':
        case 'splitColumn':
        case 'joinColumns':
        case 'wrapList':
        case 'columnsToRows':
        case 'rowsToColumns':
        case 'combineRows':
        case 'shiftTable':
        case 'copySheet':
        case 'collectSheets':
          await openTemplates(TEMPLATE_COMMANDS[cmd]);
          return;
        case 'phrases':
          await openPhrases();
          return;
        case 'aiConnect':
          await connectAi({ kind: 'menu' });
          return;
        case 'toggleLog':
          setLogOpen((x) => !x);
          return;
        case 'recordRecipe':
          if (recording === null) {
            setRecording([]);
            setStatus({ text: t('status.recordingStarted'), kind: 'hint' });
            return;
          }
          setRecording(null);
          if (recording.length === 0) {
            setStatus({ text: t('status.recordingEmpty'), kind: 'info' });
            return;
          }
          await saveRecipeAs(recording);
          return;
        case 'recipes':
          setRecipes(await core.listRecipes());
          setRecipesOpen(true);
          return;
        case 'settings': {
          const r = await openForm<SettingsResult>((done) => <SettingsDialog settings={settings} ai={ai} onDone={done} />);
          if (r) {
            setSettings(r.settings);
            localStorage.setItem('settings', JSON.stringify(r.settings));
            if (r.ai) {
              try {
                await window.api.ai.setSettings(r.ai);
              } catch (e) {
                showError(e);
              }
            }
          }
          // Ключ сохраняется кнопкой сразу — перечитываем состояние ИИ в любом случае.
          setAi(await window.api.ai.settings());
          return;
        }
        case 'switchPane':
          if (panes.length > 1) setFocus(1 - focusRef.current);
          return;
        case 'splitView':
          if (panes.length > 1) {
            setPanes([pane]);
            setLayouts([layout]);
            setFocus(0);
          } else {
            const other = docs.find((d) => d.docId !== activeId)?.docId ?? activeId;
            setPanes([pane, newPane(other)]);
            if (other === activeId) setStatus({ text: t('status.needOtherPane'), kind: 'hint' });
          }
          return;
        case 'sendToOther':
        case 'copyToOther': {
          if (!doc || !otherDoc || !otherPane) {
            setStatus({ text: t('status.needOtherPane'), kind: 'hint' });
            return;
          }
          const ss = doc.sheets.find((x) => x.id === sheetId)!;
          // Строки и столбцы — в конец таблицы соседней панели, диапазон — в её текущую ячейку.
          const { from, to } = transferSpec(sel, doc.docId, ss, 'end', otherPane.sel.active);
          if (doc.docId === otherDoc.docId && cmd === 'copyToOther' && from.kind !== 'range') {
            setStatus({ text: t('status.needRange'), kind: 'error' });
            return;
          }
          await runTransfer({
            from,
            to: { ...to, docId: otherDoc.docId, sheet: otherSheet },
            copy: cmd === 'copyToOther',
            label: t(cmd === 'copyToOther' ? 'action.transferCopy' : 'action.transfer', { from: doc.name, to: otherDoc.name }),
          });
          return;
        }
        case 'columnOrder': {
          if (!doc || !layout) return;
          const order = await openForm<number[]>((done) => <ColumnOrderDialog columns={columnChoices(layout)} onDone={done} />);
          if (!order) return;
          await run({
            label: t('op.reorderColumns.title'),
            calls: [{ op: 'reorderColumns', params: { sheet: sheetName, order: order.map((c) => `#${colToLetters(c)}`) } }],
          });
          return;
        }
        case 'rowOrder': {
          if (!doc || !layout) return;
          const keys = await openForm<{ column: string; descending: boolean; customOrder?: string[] }[]>((done) => (
            <RowOrderDialog columns={columnChoices(layout)} onDone={done} />
          ));
          if (!keys) return;
          await run({ label: t('op.sortRows.title'), calls: [{ op: 'sortRows', params: { sheet: sheetName, keys } }] });
          return;
        }
        case 'moveByCondition': {
          if (!doc || !layout) return;
          const r = await openForm<import('./dialogs').ConditionResult>((done) => (
            <ConditionDialog columns={columnChoices(layout)} sheets={doc.sheets.filter((x) => x.id !== sheetId).map((x) => x.name)} onDone={done} />
          ));
          if (!r) return;
          const label = t('op.moveRowsByCondition.title');
          if (r.to === 'newFile') {
            setBusy(true);
            try {
              const res = await core.conditionToNewFile({ docId: doc.docId, sheet: sheetId, conditions: r.conditions, join: r.join, label });
              if (!res.ok) {
                if ('error' in res) setStatus({ text: res.error.message, kind: 'error' });
                return;
              }
              for (const d of res.docs) updateDoc(d);
              setStatus({ text: `${reportText(res.report)} · ${t('status.newFile', { name: res.docs[0].name })}`, kind: 'info' });
            } catch (e) {
              showError(e);
            } finally {
              setBusy(false);
            }
            return;
          }
          await run({ label, calls: [{ op: 'moveRowsByCondition', params: { sheet: sheetName, conditions: r.conditions, join: r.join, to: r.to, ...(r.copy ? { copy: true } : {}) } }] });
          return;
        }
        case 'moveDuplicates': {
          if (!doc || !layout) return;
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="move-duplicates"
              title={t('dlg.dup.title')}
              text={t('dlg.dup.text')}
              okLabel={t('dlg.dup.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[
                { id: 'key', kind: 'column', label: t('dlg.dup.key'), optional: true, help: 'field.dupKey' },
                {
                  id: 'keep',
                  kind: 'choice',
                  label: t('dlg.dup.keep'),
                  help: 'field.dupKeep',
                  options: [
                    { value: 'first', label: t('dlg.dup.keepFirst') },
                    { value: 'last', label: t('dlg.dup.keepLast') },
                  ],
                },
                ...destinationFields(t('dlg.dup.defaultSheet')),
              ]}
              onDone={done}
            />
          ));
          if (!v) return;
          await run({
            label: t('op.moveDuplicates.title'),
            calls: [{ op: 'moveDuplicates', params: { sheet: sheetName, ...(v.key ? { key: colName(v.key as string) } : {}), keep: v.keep, ...destinationOf(v) } }],
          });
          return;
        }
        case 'moveBlankRows': {
          if (!doc || !layout) return;
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="move-blank-rows"
              title={t('dlg.blank.title')}
              text={t('dlg.blank.text')}
              okLabel={t('dlg.blank.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={destinationFields(t('dlg.blank.defaultSheet'))}
              onDone={done}
            />
          ));
          if (!v) return;
          await run({
            label: t('op.moveBlankRows.title'),
            calls: [{ op: 'moveBlankRows', params: { sheet: sheetName, ...destinationOf(v) } }],
          });
          return;
        }
        case 'moveRowsToSheet': {
          if (!doc || !layout) return;
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="rows-to-sheet"
              title={t('dlg.rowsTo.title')}
              text={t('dlg.rowsTo.text')}
              okLabel={t('dlg.rowsTo.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[
                { id: 'rows', kind: 'text', label: t('dlg.rowsTo.rows'), help: 'field.rowsSpec', placeholder: t('dlg.rowsTo.placeholder') },
                { id: 'sheet', kind: 'text', label: t('dlg.rowsTo.sheet'), initial: t('dlg.rowsTo.defaultSheet') },
                { id: 'copy', kind: 'check', label: t('dlg.tidy.copySimple') },
              ]}
              onDone={done}
            />
          ));
          if (!v) return;
          const rows = parseRowSpecs(String(v.rows ?? ''));
          const target = String(v.sheet ?? '').trim();
          if (!rows || !target) {
            setStatus({ text: t('dlg.rowsTo.bad'), kind: 'error' });
            return;
          }
          await run({
            label: t('op.moveRowsToSheet.title'),
            calls: [{ op: 'moveRowsToSheet', params: { sheet: sheetName, rows, to: { sheet: target }, ...(v.copy ? { copy: true } : {}) } }],
          });
          return;
        }
        case 'splitByCount': {
          if (!doc || !layout) return;
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="split-by-count"
              title={t('dlg.splitN.title')}
              text={t('dlg.splitN.text')}
              okLabel={t('dlg.splitN.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[
                { id: 'count', kind: 'text', label: t('dlg.splitN.count'), initial: '100' },
                { id: 'prefix', kind: 'text', label: t('dlg.splitN.prefix'), optional: true, help: 'field.splitPrefix' },
              ]}
              onDone={done}
            />
          ));
          if (!v) return;
          const count = Number(String(v.count ?? '').trim());
          const prefix = String(v.prefix ?? '').trim();
          if (!Number.isInteger(count) || count < 1) {
            setStatus({ text: t('dlg.splitN.bad'), kind: 'error' });
            return;
          }
          await run({
            label: t('op.splitByCount.title'),
            calls: [{ op: 'splitByCount', params: { sheet: sheetName, count, ...(prefix ? { prefix } : {}) } }],
          });
          return;
        }
        case 'fillDown': {
          if (!doc || !layout) return;
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="fill-down"
              title={t('dlg.fillDown.title')}
              text={t('dlg.fillDown.text')}
              okLabel={t('dlg.fillDown.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[{ id: 'columns', kind: 'columns', label: t('dlg.fillDown.columns') }]}
              onDone={done}
            />
          ));
          if (!v) return;
          const cols = v.columns as string[];
          await run({
            label: t('op.fillDown.title'),
            calls: [{ op: 'fillDown', params: { sheet: sheetName, ...(cols.length ? { columns: cols.map(colName) } : {}) } }],
          });
          return;
        }
        case 'selective': await chooseCells(); return;
        case 'reconcile':
        case 'lastReport':
        case 'stock':
        case 'transferByKey': {
          try { await workshop(cmd); } catch(e) { showError(e); }
          return;
        }
        case 'moveValues': {
          if (!doc || !layout) return;
          const from = Math.min(sel.active.col, Math.max(colsN - 1, 0));
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="move-values"
              title={t('dlg.moveValues.title')}
              text={t('dlg.moveValues.text')}
              okLabel={t('dlg.moveValues.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[
                { id: 'from', kind: 'column', label: t('dlg.moveValues.from'), initial: from },
                { id: 'to', kind: 'column', label: t('dlg.moveValues.to'), initial: from + 1 < colsN ? from + 1 : 0 },
                {
                  id: 'fill',
                  kind: 'choice',
                  label: t('dlg.moveValues.fill'),
                  help: 'field.valuesFill',
                  options: [
                    { value: 'empty', label: t('dlg.moveValues.fillEmpty') },
                    { value: 'all', label: t('dlg.moveValues.fillAll') },
                  ],
                },
                { id: 'copy', kind: 'check', label: t('dlg.moveValues.copy'), help: 'field.copy' },
              ]}
              onDone={done}
            />
          ));
          if (!v) return;
          await run({
            label: t('op.moveValuesBetweenColumns.title'),
            calls: [{ op: 'moveValuesBetweenColumns', params: { sheet: sheetName, from: v.from, to: v.to, fill: v.fill, ...(v.copy ? { copy: true } : {}) } }],
          });
          return;
        }
        case 'moveByList': {
          if (!doc || !layout) return;
          const others = doc.sheets.filter((x) => x.id !== sheetId).map((x) => x.name);
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="move-by-list"
              title={t('dlg.byList.title')}
              text={t('dlg.byList.text')}
              okLabel={t('dlg.byList.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[
                { id: 'key', kind: 'column', label: t('dlg.byList.key') },
                { id: 'other', kind: 'sheet', label: t('dlg.byList.other'), sheets: others },
                { id: 'otherKey', kind: 'otherColumn', label: t('dlg.byList.otherKey'), of: 'other' },
                {
                  id: 'when',
                  kind: 'choice',
                  label: t('dlg.byList.when'),
                  options: [
                    { value: 'absent', label: t('dlg.byList.absent') },
                    { value: 'present', label: t('dlg.byList.present') },
                  ],
                },
                { id: 'to', kind: 'text', label: t('dlg.byList.to'), initial: t('dlg.byList.defaultSheet') },
                { id: 'copy', kind: 'check', label: t('dlg.byList.copy'), help: 'field.copy' },
              ]}
              onDone={done}
            />
          ));
          if (!v) return;
          await run({
            label: t('op.moveRowsByKey.title'),
            calls: [
              {
                op: 'moveRowsByKey',
                params: {
                  sheet: sheetName,
                  key: colName(v.key as string),
                  other: v.other,
                  ...(v.otherKey ? { otherKey: v.otherKey } : {}),
                  when: v.when,
                  to: { sheet: (v.to as string).trim() },
                  ...(v.copy ? { copy: true } : {}),
                },
              },
            ],
          });
          return;
        }
        case 'orderLike': {
          if (!doc || !layout) return;
          const others = doc.sheets.filter((x) => x.id !== sheetId).map((x) => x.name);
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="order-like"
              title={t('dlg.orderLike.title')}
              text={t('dlg.orderLike.text')}
              okLabel={t('dlg.orderLike.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[
                { id: 'key', kind: 'column', label: t('dlg.orderLike.key') },
                { id: 'like', kind: 'sheet', label: t('dlg.orderLike.like'), sheets: others },
                { id: 'likeKey', kind: 'otherColumn', label: t('dlg.orderLike.likeKey'), of: 'like' },
                {
                  id: 'rest',
                  kind: 'choice',
                  label: t('dlg.orderLike.rest'),
                  options: [
                    { value: 'end', label: t('dlg.orderLike.restEnd') },
                    { value: 'start', label: t('dlg.orderLike.restStart') },
                  ],
                },
              ]}
              onDone={done}
            />
          ));
          if (!v) return;
          await run({
            label: t('op.orderRowsLike.title'),
            calls: [{ op: 'orderRowsLike', params: { sheet: sheetName, key: colName(v.key as string), like: v.like, ...(v.likeKey ? { likeKey: v.likeKey } : {}), rest: v.rest } }],
          });
          return;
        }
        case 'appendRows': {
          if (!doc || !layout) return;
          const others = doc.sheets.filter((x) => x.id !== sheetId).map((x) => x.name);
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="append-rows"
              title={t('dlg.appendRows.title')}
              text={t('dlg.appendRows.text')}
              okLabel={t('dlg.appendRows.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[
                { id: 'from', kind: 'sheet', label: t('dlg.appendRows.from'), sheets: others },
                { id: 'uniqueBy', kind: 'column', label: t('dlg.appendRows.unique'), optional: true },
                { id: 'move', kind: 'check', label: t('dlg.appendRows.move') },
              ]}
              onDone={done}
            />
          ));
          if (!v) return;
          await run({
            label: t('op.appendRows.title'),
            calls: [{ op: 'appendRows', params: { sheet: sheetName, from: v.from, ...(v.uniqueBy ? { uniqueBy: colName(v.uniqueBy as string) } : {}), ...(v.move ? { move: true } : {}) } }],
          });
          return;
        }
        case 'groupRows':
        case 'splitSheets': {
          if (!doc || !layout) return;
          const split = cmd === 'splitSheets';
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId={split ? 'split-sheets' : 'group-rows'}
              title={t(split ? 'dlg.split.title' : 'dlg.group.title')}
              text={t(split ? 'dlg.split.text' : 'dlg.group.text')}
              okLabel={t(split ? 'dlg.split.ok' : 'dlg.group.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[
                { id: 'column', kind: 'column', label: t(split ? 'dlg.split.column' : 'dlg.group.column'), initial: Math.min(sel.active.col, Math.max(colsN - 1, 0)) },
                ...(split ? [{ id: 'prefix', kind: 'text' as const, label: t('dlg.split.prefix'), optional: true, help: 'field.splitPrefix' }] : []),
              ]}
              onDone={done}
            />
          ));
          if (!v) return;
          const column = colName(v.column as string);
          const prefix = ((v.prefix as string | undefined) ?? '').trim();
          await run({
            label: t(split ? 'op.splitByColumn.title' : 'op.groupRows.title'),
            calls: [{ op: split ? 'splitByColumn' : 'groupRows', params: { sheet: sheetName, column, ...(prefix ? { prefix } : {}) } }],
          });
          return;
        }
        case 'packColumn': {
          if (!doc || !layout) return;
          const v = await openForm<FormValues>((done) => (
            <FormDialog
              testId="pack-column"
              title={t('dlg.pack.title')}
              text={t('dlg.pack.text')}
              okLabel={t('dlg.pack.ok')}
              columns={columnChoices(layout)}
              headersOf={headersOfCurrent}
              fields={[{ id: 'columns', kind: 'columns', label: t('dlg.pack.columns'), help: 'field.packCols' }]}
              onDone={done}
            />
          ));
          if (!v) return;
          const cols = v.columns as string[];
          await run({
            label: t('op.packColumn.title'),
            calls: [{ op: 'packColumn', params: { sheet: sheetName, ...(cols.length ? { columns: cols } : {}) } }],
          });
          return;
        }
        case 'transpose': {
          if (!doc || !layout) return;
          const src = clampRect(sel.ranges[0], Math.max(layout.rows, 1), Math.max(layout.cols, 1));
          const to = await openForm<string>((done) => (
            <InputDialog
              title={t('dlg.transpose.title')}
              text={t('dlg.transpose.text')}
              placeholder={t('dlg.transpose.placeholder')}
              allowEmpty
              validate={(v) => (parseSheetRange(v) ? null : t('dlg.badCell'))}
              testId="transpose"
              onDone={done}
            />
          ));
          if (to === null) return;
          await run({
            label: t('op.transpose.title'),
            // Адрес без листа — на листе диапазона (так понимает операция).
            calls: [{ op: 'transpose', params: { range: rangeRef(sheetName, src), ...(to ? { to } : {}) } }],
          });
          return;
        }
        case 'moveByAddress': {
          if (!doc) return;
          const text = await openForm<string>((done) => (
            <InputDialog
              title={t('dlg.address.title')}
              text={t('dlg.address.text')}
              placeholder={t('dlg.address.placeholder')}
              validate={(v) => (parseAddressMove(v, sheetName) ? null : t('dlg.address.bad'))}
              testId="address"
              onDone={done}
            />
          ));
          const mv = text ? parseAddressMove(text, sheetName) : null;
          if (!mv) return;
          await run({ label: t('action.address', { text: text! }), calls: [{ op: 'moveRange', params: { ...mv, mode: 'replace' } }] });
          return;
        }
        case 'sheetToFile': {
          if (!doc) return;
          const r = await openForm<{ docId: string; copy: boolean }>((done) => (
            <SheetToFileDialog sheet={sheetName} docs={docs.filter((d) => d.docId !== doc.docId)} onDone={done} />
          ));
          if (!r) return;
          const dst = docs.find((d) => d.docId === r.docId)!;
          await runTransfer({
            from: { docId: doc.docId, sheet: sheetId, kind: 'sheet' },
            to: { docId: dst.docId, mode: 'newSheet' },
            copy: r.copy,
            label: t('action.sheetToFile', { sheet: sheetName, to: dst.name }),
          });
          return;
        }
        case 'zoomIn':
          setZoom((z) => Math.min(2, Math.round((z + 0.1) * 10) / 10));
          return;
        case 'zoomOut':
          setZoom((z) => Math.max(0.5, Math.round((z - 0.1) * 10) / 10));
          return;
        case 'zoomReset':
          setZoom(1);
          return;
        case 'theme':
          setTheme((x) => (x === 'dark' ? 'light' : 'dark'));
          return;
        case 'toggleHistory':
          setHistoryOpen((x) => !x);
          return;
        case 'shortcuts':
          await ask({ title: t('dlg.shortcuts.title'), body: <ShortcutsBody />, buttons: [{ label: t('dlg.close'), value: 'ok', primary: true }], cancel: 'ok' });
          return;
        case 'help':
          await openForm<null>((done) => <HelpDialog onClose={() => done(null)} />);
          return;
        case 'openDemo': {
          // Учебный файл копируется в «Документы» (если его там ещё нет) и открывается оттуда.
          try {
            await openPath(await window.api.demoPath());
          } catch (e) {
            showError(e);
          }
          return;
        }
        case 'recover':
          await showRecovery();
          return;
      }
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [enabled, runCommand, connectAi, layout, doc, docs, panes, pane, activeId, sheetId, sheetName, sel, mark, hist, otherDoc, otherPane, otherSheet, recording, settings, openPath, save, saveAs, closeDoc, run, runTransfer, openForm, applyUndo, updateDoc, saveRecipeAs, ask, showError, runKeyTransfer, chooseCells, workshop, showRecovery],
  );

  const commandRef = useRef(command);
  commandRef.current = command;

  useEffect(() => window.api.onMenu((cmd) => commandRef.current(cmd)), []);
  useEffect(() => window.api.onOpenPath((p) => openPath(p)), [openPath]);

  // ───────── клавиатура ─────────

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (dialog || form || recipesOpen) return; // окно обрабатывает клавиши само
      const target = e.target as HTMLElement;
      const typing = target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT';
      // Из строки команд работают только сочетания о самих командах: Ctrl+C, Ctrl+Z и другие правят её текст.
      if (typing && target.dataset.testid !== 'command-input') return;
      // Строка пуста — отменять в ней нечего, поэтому Ctrl+Z сразу после команды возвращает таблицу.
      const emptyBar = typing && !(target as HTMLInputElement).value;
      for (const m of MENU) {
        for (const it of m.items) {
          if (it === '-' || !it.key || !keyMatches(e, it.key) || (typing && !FROM_COMMAND_BAR.has(it.cmd) && !(emptyBar && (it.cmd === 'undo' || it.cmd === 'redo')))) continue;
          if (it.cmd === 'cancelCut' && ctx) return;
          e.preventDefault();
          commandRef.current(it.cmd);
          return;
        }
      }
      if (typing || !doc || e.altKey) return;
      const { row, col } = e.shiftKey ? cursorOf(sel) : sel.active;
      const rowsN = layout?.rows ?? 1;
      const colsN = layout?.cols ?? 1;
      const page = 20;
      const moves: Record<string, [number, number]> = {
        ArrowUp: [e.ctrlKey ? 0 : row - 1, col],
        ArrowDown: [e.ctrlKey ? Math.max(rowsN - 1, 0) : row + 1, col],
        ArrowLeft: [row, e.ctrlKey ? 0 : col - 1],
        ArrowRight: [row, e.ctrlKey ? Math.max(colsN - 1, 0) : col + 1],
        PageUp: [row - page, col],
        PageDown: [row + page, col],
        Home: [e.ctrlKey ? 0 : row, 0],
        End: [e.ctrlKey ? Math.max(rowsN - 1, 0) : row, Math.max(colsN - 1, 0)],
        Enter: [row + 1, col],
        Tab: [row, col + 1],
      };
      const mv = moves[e.key];
      if (mv) {
        e.preventDefault();
        moveSel(mv[0], mv[1], e.shiftKey && e.key !== 'Enter' && e.key !== 'Tab');
        return;
      }
      if (e.key === 'ContextMenu' || (e.key === 'F10' && e.shiftKey)) {
        e.preventDefault();
        setCtx({ x: window.innerWidth / 2, y: window.innerHeight / 2 });
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [dialog, form, recipesOpen, ctx, doc, sel, layout, moveSel]);

  // Ctrl+колесо — масштаб.
  useEffect(() => {
    const w = (e: WheelEvent) => {
      if (!e.ctrlKey) return;
      e.preventDefault();
      commandRef.current(e.deltaY < 0 ? 'zoomIn' : 'zoomOut');
    };
    window.addEventListener('wheel', w, { passive: false });
    return () => window.removeEventListener('wheel', w);
  }, []);

  // Тестовый доступ к состоянию (используют e2e-тесты).
  useEffect(() => {
    (window as unknown as { __perest: unknown }).__perest = {
      sel,
      docs,
      activeId,
      panes,
      focus: focusRef.current,
      pointOfPane: (i: number, row: number, col: number) => gridRefs.current[i]?.pointOf(row, col),
      sheetId,
      mark,
      hist,
      pointOf: (row: number, col: number) => grid.current?.pointOf(row, col),
      // Отображаемые значения прямоугольника — так тест проверяет, что видит пользователь.
      read: async (r1: number, c1: number, r2: number, c2: number) => {
        if (!activeId) return [];
        const vp = await core.viewport(activeId, sheetId, { r1, c1, r2, c2 });
        const grid = Array.from({ length: r2 - r1 + 1 }, () => Array<string>(c2 - c1 + 1).fill(''));
        for (const [r, c, text] of vp.cells) grid[r - r1][c - c1] = text;
        return grid;
      },
    };
  });

  const onDrop = useCallback(
    (d: Drop) => {
      if (!layout) return;
      const p = planDrop(d, sheetName, layout.rows, layout.cols);
      // Обычное перетаскивание диапазона на занятое место — диалог с четырьмя вариантами.
      const plain = d.kind === 'range' && !d.mods.shift && !d.mods.ctrl && !d.mods.alt;
      run(p, plain && d.kind === 'range' ? { occupied: { rect: d.rect, to: d.to } } : {});
    },
    [layout, sheetName, run],
  );

  const ctxItems: (MenuItem | '-')[] = [
    { cmd: 'cut' },
    { cmd: 'copy' },
    { cmd: 'paste', disabled: !enabled.paste },
    { cmd: 'pasteShift', disabled: !enabled.pasteShift },
    '-',
    ...(sel.kind !== 'cols' ? [{ cmd: 'rowsUp' }, { cmd: 'rowsDown' }] : []),
    ...(sel.kind !== 'rows' ? [{ cmd: 'colsLeft' }, { cmd: 'colsRight' }] : []),
    { cmd: 'toStart' },
    { cmd: 'toEnd' },
    { cmd: 'swap', disabled: !enabled.swap },
    { cmd: 'selective', disabled: !enabled.selective },
    { cmd: 'reconcile', disabled: !enabled.reconcile },
    { cmd: 'stock', disabled: !enabled.stock },
    ...(panes.length > 1
      ? (['-', { cmd: 'sendToOther', disabled: !enabled.sendToOther }, { cmd: 'copyToOther', disabled: !enabled.copyToOther }] as (MenuItem | '-')[])
      : []),
    '-',
    { cmd: 'undo', disabled: !enabled.undo },
    { cmd: 'redo', disabled: !enabled.redo },
  ];

  const renderPane = (i: number) => {
    const p = panes[i];
    const d = paneDocs[i];
    const l = layouts[i];
    const sh = sheetOf(p, d);
    const split = panes.length > 1;
    const markView = mark && d && mark.docId === d.docId && mark.sheet === sh ? { rects: mark.sel.ranges, mode: mark.mode } : null;
    return (
      <div
        key={i}
        className={`pane ${split && i === focusRef.current ? 'focused' : ''}`}
        data-testid={`pane-${i}`}
        onMouseDownCapture={() => setFocus(i)}
      >
        {split && (
          <div className="pane-title">
            <select
              aria-label={t('pane.pick')}
              data-tip="pane.pick"
              value={p.docId ?? ''}
              onChange={(e) => {
                setFocus(i);
                patchPane(i, newPane(e.target.value || null));
              }}
            >
              {!p.docId && <option value="">{t('pane.empty')}</option>}
              {docs.map((x) => (
                <option key={x.docId} value={x.docId}>
                  {x.dirty ? '● ' : ''}
                  {x.name}
                </option>
              ))}
            </select>
          </div>
        )}
        {d && l ? (
          <Grid
            ref={(g) => {
              gridRefs.current[i] = g;
            }}
            layout={l}
            zoom={zoom}
            version={`${d.docId}:${d.version}:${sh}`}
            fetch={(rect: Rect) => core.viewport(d.docId, sh, rect)}
            sel={p.sel}
            onSel={(s) => patchPane(i, { sel: s })}
            mark={markView}
            onDrop={onDrop}
            onHint={setHint}
            onContextMenu={(x, y) => {
              setFocus(i);
              setCtx({ x, y });
            }}
          />
        ) : (
          <div className={`empty ${dragOver ? 'drag-over' : ''}`}>
            <div>{t('empty.text')}</div>
            <button className="primary" onClick={() => command('open')}>
              {t('cmd.open')}
            </button>
          </div>
        )}
        {d && (
          <SheetTabs
            doc={d}
            sheet={sh}
            onPick={(id) => patchPane(i, { sheet: id, sel: cellSel(0, 0) })}
            onMove={(name, position) => {
              setFocus(i);
              run({ label: t('op.moveSheet.title'), calls: [{ op: 'moveSheet', params: { sheet: name, position } }] });
            }}
          />
        )}
      </div>
    );
  };

  return (
    <div
      className="app"
      onDragOver={(e) => {
        if (e.dataTransfer.types.includes('Files')) {
          e.preventDefault();
          setDragOver(true);
        }
      }}
      onDragLeave={() => setDragOver(false)}
      onDrop={async (e) => {
        setDragOver(false);
        if (!e.dataTransfer.files.length) return;
        e.preventDefault();
        for (const f of Array.from(e.dataTransfer.files)) await openPath(window.api.pathForFile(f));
      }}
    >
      <Toolbar
        enabled={enabled}
        onCmd={command}
        onDataMenu={(x, y) =>
          setCtx({
            x,
            y,
            items: (MENU.find((m) => m.menu === 'menu.data')?.items ?? []).map((it) => (it === '-' ? it : { cmd: it.cmd, disabled: enabled[it.cmd] === false })),
          })
        }
      />
      {recoveries > 0 && (
        <aside className="recovery-banner" data-testid="recovery-banner">
          <span>{t('banner.recovery', { n: recoveries })}</span>
          <button type="button" data-tip="cmd.recover" onClick={showRecovery}>{t('dlg.recovery.title')}</button>
          <button type="button" onClick={() => setRecoveries(0)}>{t('dlg.recovery.later')}</button>
        </aside>
      )}
      <CommandBar
        ref={cmdBar}
        names={names}
        phrases={phrases}
        busy={busy}
        aiRunning={aiRunning}
        aiEnabled={!!ai?.enabled}
        onStop={() => window.api.ai.cancel()}
        disabled={!doc}
        recording={recording ? recording.length : null}
        onRun={(text) => runCommand(text)}
        onStopRecording={() => command('recordRecipe')}
        onEscape={() => grid.current?.focus()}
        onHelp={() => command('commandHelp')}
        onTemplates={() => command('templates')}
        onPhrases={() => command('phrases')}
      />
      {logOpen && doc && (
        <CommandLog
          entries={log}
          canUndo={(e) => e.docId === doc.docId && e.histIndex === hist.items.length - hist.undone - 1}
          onUndo={() => command('undo')}
          onSaveRecipe={(e) => saveRecipeAs(e.recipe ?? [], e.text)}
          onLearn={learnPhrase}
          onTeach={(e) => openPhrases({ phrase: e.text, kind: 'command', command: '' })}
          onConnect={ai?.hasKey ? undefined : () => command('aiConnect')}
          onClose={() => setLogOpen(false)}
        />
      )}
      <DocTabs docs={docs} active={activeId} onPick={setActiveId} onClose={closeDoc} />
      {doc && <FormulaBar info={cell} />}
      <div className="middle">
        <div className="panes">{panes.map((_, i) => renderPane(i))}</div>
        {doc && historyOpen && (
          <HistoryPanel
            items={hist.items}
            undone={hist.undone}
            onPick={async (i) => {
              try {
                applyUndo(await core.undoTo(doc.docId, i));
              } catch (e) {
                showError(e);
              }
            }}
            onClose={() => setHistoryOpen(false)}
          />
        )}
      </div>
      <StatusBar
        stats={stats}
        message={hint || (busy ? t('status.busy') : status.text)}
        kind={hint ? 'hint' : status.kind}
        zoom={zoom}
        onZoom={setZoom}
      />
      <TipLayer hoverEnabled={settings.tips !== false} />
      {form}
      {recipesOpen && recipes && (
        <RecipesDialog
          recipes={recipes}
          canRun={!!doc}
          onClose={() => setRecipesOpen(false)}
          onRun={(name) => {
            setRecipesOpen(false);
            runCommand(t('recipe.label', { name }), () => core.runRecipe(doc!.docId, sheetId, name));
          }}
          onSave={async (r, oldName) => {
            try {
              setRecipes(await core.saveRecipe(r, oldName));
            } catch (e) {
              showError(e);
            }
          }}
          onDelete={async (name) => {
            const a = await ask({
              title: t('dlg.recipes.delete'),
              message: t('dlg.recipes.deleteConfirm', { name }),
              buttons: [
                { label: t('dlg.recipes.delete'), value: 'del' },
                { label: t('dlg.cancel'), value: 'cancel', primary: true },
              ],
              cancel: 'cancel',
            });
            if (a.value === 'del') setRecipes(await core.deleteRecipe(name));
          }}
          onExport={async () => {
            const path = await window.api.saveJsonDialog(t('recipes.fileName'));
            if (!path) return;
            try {
              await core.exportRecipes(path, recipes.map((r) => r.name));
              setStatus({ text: t('status.recipesExported', { path }), kind: 'info' });
            } catch (e) {
              showError(e);
            }
          }}
          onImport={async () => {
            const path = await window.api.openJsonDialog();
            if (!path) return;
            try {
              const r = await core.importRecipes(path);
              setRecipes(r.recipes);
              setStatus({ text: t('status.recipesImported', { n: r.added }), kind: 'info' });
            } catch (e) {
              showError(e);
            }
          }}
          onAddPresets={async () => {
            try {
              const r = await core.addPresetRecipes();
              setRecipes(r.recipes);
              setStatus({ text: t(r.added ? 'status.presetsAdded' : 'status.presetsPresent', { n: r.added }), kind: 'info' });
            } catch (e) {
              showError(e);
            }
          }}
          onAddFromCatalog={async (names) => {
            try {
              const r = await core.addPresetRecipes(names);
              setRecipes(r.recipes);
              setStatus({ text: t(r.added ? 'status.presetsAdded' : 'status.presetsPresent', { n: r.added }), kind: 'info' });
            } catch (e) {
              showError(e);
            }
          }}
        />
      )}
      {ctx && <ContextMenu x={ctx.x} y={ctx.y} items={ctx.items ?? ctxItems} onPick={command} onClose={() => setCtx(null)} />}
      {dialog && (
        <Dialog
          spec={dialog.spec}
          onClose={(value, checked) => {
            dialog.resolve({ value, checked });
            setDialog(null);
            grid.current?.focus();
          }}
        />
      )}
    </div>
  );
}

/** Подвижный угол выделения (противоположный якорю) — от него считается Shift+стрелка. */
function cursorOf(sel: Sel) {
  const r = sel.ranges.at(-1)!;
  return { row: r.r1 === sel.anchor.row ? r.r2 : r.r1, col: r.c1 === sel.anchor.col ? r.c2 : r.c1 };
}

function reportText(r: ReportDTO): string {
  const tail = r.notes.length ? ` · ${r.notes.join(' · ')}` : '';
  return t('report.done', { steps: r.steps.join('; ') }) + tail;
}

/** Столбцы для окон: «Цена (B)» и строгая ссылка «#B». */
function columnChoices(l: SheetLayout): ColumnChoice[] {
  return Array.from({ length: l.cols }, (_, c) => {
    const letters = colToLetters(c);
    const h = l.hasHeader ? l.headers[c] : '';
    return { label: h ? `${h} (${letters})` : letters, ref: `#${letters}` };
  });
}

/**
 * Что и как переносить между панелями. where: 'cells' — заменить ячейки с текущей (Ctrl+V),
 * 'insert' — вставить со сдвигом (Ctrl+Shift+V), 'end' — строки/столбцы в конец таблицы.
 */
function transferSpec(
  sel: Sel,
  docId: string,
  sheet: { id: number; rows: number; cols: number },
  where: 'cells' | 'insert' | 'end',
  at: { row: number; col: number },
): { from: TransferFrom; to: Omit<TransferTo, 'docId' | 'sheet'> } {
  if (sel.kind === 'rows') {
    const from: TransferFrom = { docId, sheet: sheet.id, kind: 'rows', rows: selRows(sel, sheet.rows) };
    if (where === 'cells') return { from, to: { mode: 'cells', row: at.row, col: 0 } };
    return { from, to: { mode: 'insertRows', row: where === 'end' ? undefined : at.row } };
  }
  if (sel.kind === 'cols') {
    const from: TransferFrom = { docId, sheet: sheet.id, kind: 'cols', cols: selCols(sel, sheet.cols) };
    if (where === 'cells') return { from, to: { mode: 'cells', row: 0, col: at.col } };
    return { from, to: { mode: 'insertCols', col: where === 'end' ? undefined : at.col } };
  }
  const rect = clampRect(sel.ranges[0], Math.max(sheet.rows, 1), Math.max(sheet.cols, 1));
  const from: TransferFrom = { docId, sheet: sheet.id, kind: 'range', rect };
  return { from, to: { mode: where === 'insert' ? 'insertRows' : 'cells', row: at.row, col: at.col } };
}
