import ExcelJS from 'exceljs';
import { PassThrough } from 'node:stream';
import { colToLetters } from '../address';
import { t } from '../i18n';
import type { KeyPlan, Reconciliation } from '../ops/keys';
import type { KeyFill } from '../key-schema';
import type { ReportFilter, ReviewLine } from '../../service/types';

type Value = string | number | boolean | null;
type Entry = Reconciliation['source'][number];
export function selected(r: Entry, filter: ReportFilter) {
  switch (filter) {
    case 'success': return r.writes > 0;
    case 'skipped': return r.writes === 0;
    case 'missing': return r.decision === 'missing' || r.decision === 'added';
    case 'matched': return r.decision === 'matched' || r.decision === 'existing';
    case 'same': return r.decision === 'matched' && !r.differences.length;
    case 'different': return r.differences.length > 0;
    case 'price': return r.differences.some((h) => /цен|цін|price/i.test(h));
    case 'quantity': return r.differences.some((h) => /остат|колич|залиш|кільк|приход|stock|qty/i.test(h));
    case 'protected': return !!r.skipped.formula;
    case 'duplicate': return r.decision === 'duplicate';
    case 'blank': return r.decision === 'blank';
    case 'conflict': return ['duplicate','blank'].includes(r.decision) || !!(r.skipped.merged || r.skipped.formula || r.skipped.busy);
    default: return true;
  }
}

export function reviewLine(r: Entry): ReviewLine {
  const status = r.decision === 'matched' && !r.writes ? 'unchanged' : r.decision;
  const reasons = Object.entries(r.skipped).map(([id, n]) => t(`recon.skip.${id}`) + ' (' + n + ')');
  return { key: r.key, product: r.product, differences: r.differences.join(', '), result: t(`recon.row.${status}`), details: reasons.join(', ') };
}

export interface ReportInput {
  from: string;
  to: string;
  move: boolean;
  fill: KeyFill;
  plan: KeyPlan;
  audit: Reconciliation;
  actual: boolean;
  before: Value[];
  sourceBefore: Value[];
  stock: boolean;
}

/** Снимок плана до переноса. Записываем строки сразу, в памяти остаётся сжатый архив. */
export async function reconciliationXlsx(input: ReportInput, filter: ReportFilter): Promise<Buffer> {
  const { audit, plan } = input;
  const stream = new PassThrough();
  const chunks: Buffer[] = [];
  stream.on('data', (chunk: Buffer) => chunks.push(chunk));
  const book = new ExcelJS.stream.xlsx.WorkbookWriter({ stream, useStyles: true });
  function table(title: string, labels: string[], widths: number[]) {
    const ws = book.addWorksheet(title, { views: [{ state: 'frozen', ySplit: 1 }] });
    ws.columns = widths.map((width) => ({ width }));
    const head = ws.addRow(labels.map((id) => t(`recon.${id}`)));
    head.height = 24;
    head.eachCell((cell) => {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF245380' } };
      cell.alignment = { vertical: 'middle' };
    });
    head.commit();
    let last = 1;
    return {
      add(values: Value[]) {
        // ExcelJS записывает строковые значения как текст, в том числе артикулы с "=" и ведущими нулями.
        ws.addRow(values.map((v) => typeof v === 'string' && v.length > 32767 ? v.slice(0, 32765) + '…' : v)).commit();
        last++;
      },
      finish() {
        ws.autoFilter = 'A1:' + colToLetters(labels.length - 1) + last;
        ws.commit();
      },
    };
  }

  const summary = table(t('recon.summary'), ['metric', 'value'], [42, 74]);
  summary.add([t('recon.kind'), t(input.actual ? 'recon.actual' : 'recon.draft')]);
  summary.add([t('recon.from'), input.from]);
  summary.add([t('recon.to'), input.to]);
  summary.add([t('recon.mode'), t(input.stock ? 'op.stock.title' : input.move ? 'recon.move' : 'recon.copy')]);
  summary.add([t('recon.filter'), t(`recon.filter.${filter}`)]);
  if (!input.stock) summary.add([t('dlg.key.fill'), t(`recon.fill.${input.fill}`)]);
  summary.add([t('recon.sourceRows'), audit.source.length]);
  summary.add([t('recon.changedRows'), plan.rowsTouched]);
  summary.add([t('recon.added'), plan.added]);
  summary.add([t('recon.writes'), plan.writes.length]);
  summary.add([t('recon.replaced'), plan.replaced]);
  summary.add([t('recon.targetOnly'), audit.targetOnly.length]);
  if (plan.missingFormulas) summary.add([t('recon.warning'), t('note.addedFormulas')]);
  summary.finish();

  const rows = table(t('recon.rows'), ['key', 'product', 'sourceRow', 'targetRow', 'result', 'writes', 'differences', 'reasons'], [32, 36, 22, 23, 36, 22, 40, 78]);
  for (const r of audit.source) {
    if (!selected(r, filter)) continue;
    const line = reviewLine(r);
    rows.add([r.key, r.product, r.row + 1, r.target === undefined ? null : r.target + 1, line.result, r.writes, line.differences, line.details]);
  }
  rows.finish();
  const unmatched = table(t('recon.targetOnly'), ['key', 'targetRow'], [48, 23]);
  if (filter === 'all' || filter === 'missing') for (const r of audit.targetOnly) unmatched.add([r.key, r.row + 1]);
  unmatched.finish();

  const changesTable = (page: number) => table(t('recon.changes') + (page === 1 ? '' : ' ' + page),
    ['key', 'product', 'cellFrom', 'cellTo', 'sourceBefore', 'before', 'quantity', 'sourceAfter', 'after', 'clear'], [32, 32, 21, 24, 23, 24, 18, 23, 24, 24]);
  let page = 1;
  let changes = changesTable(page);
  let index = 0;
  let printed = 0;
  for (const r of audit.source) {
    if (!selected(r, filter)) {
      index += r.writes;
      continue;
    }
    for (let n = 0; n < r.writes; n++) {
      if (printed && printed % 1_048_575 === 0) {
        changes.finish();
        changes = changesTable(++page);
      }
      const w = plan.writes[index];
      const clear = input.move && !input.stock && !plan.sourceKeys.includes(w.from.col);
      const source = input.sourceBefore[index];
      const after = input.stock ? plan.debits[index].value : clear ? null : source;
      const amount = input.stock ? Math.round((Number(source) - Number(after)) * 1000) / 1000 : null;
      changes.add([r.key, r.product, colToLetters(w.from.col) + (w.from.row + 1), colToLetters(w.col) + (w.row + 1),
        source, input.before[index], amount, after, w.value, t(clear ? 'recon.yes' : 'recon.no')]);
      index++;
      printed++;
    }
  }
  changes.finish();
  await book.commit();
  return Buffer.concat(chunks);
}
