// Адаптер ExcelJS. Вся работа с библиотекой — только здесь, чтобы её можно было заменить.
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import type { RawCellContent } from 'hyperformula';
import { cellKey, parseKey, parseRect, rectToA1, type Rect } from '../address';
import { t } from '../i18n';
import { emptyMeta, type CellMeta, type SheetMeta } from '../meta';
import { cleanSheet, normalizePackage, resolvePart } from './package';
import { protectText } from '../text';
import { Workbook, type SheetInput } from '../workbook';
import { parseSharedStrings, scanSheet, styleKey, unescapeXml, type ScannedSheet } from './fast-sheet';

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;

export const dateToSerial = (d: Date): number => (d.getTime() - EXCEL_EPOCH) / MS_PER_DAY;

/** Что в файле не сохранится без потерь — по составу zip-архива. */
export async function detectLosses(data: ArrayBuffer | Uint8Array): Promise<string[]> {
  return lossesOf(await JSZip.loadAsync(data));
}

async function lossesOf(zip: JSZip): Promise<string[]> {
  const files = Object.keys(zip.files);
  const count = (re: RegExp) => files.filter((f) => re.test(f)).length;
  const out: string[] = [];
  const charts = count(/^xl\/charts\/chart\d+\.xml$/);
  const pivots = count(/^xl\/pivotTables\/pivotTable\d+\.xml$/);
  const images = count(/^xl\/media\//);
  const slicers = count(/^xl\/slicers\/slicer\d+\.xml$/);
  if (charts) out.push(t('io.loss.charts', { n: charts }));
  if (pivots) out.push(t('io.loss.pivots', { n: pivots }));
  if (files.includes('xl/vbaProject.bin')) out.push(t('io.loss.vba'));
  if (images) out.push(t('io.loss.images', { n: images }));
  if (slicers) out.push(t('io.loss.slicers', { n: slicers }));
  // 1С кладёт в каждый лист пустой рисунок — фигур в нём нет, предупреждать не о чем.
  let drawings = 0;
  for (const f of files) if (/^xl\/drawings\/drawing\d+\.xml$/.test(f) && /Anchor\b/.test(await zip.file(f)!.async('string'))) drawings++;
  if (!charts && drawings > images) out.push(t('io.loss.shapes'));
  return out;
}

export { protectText } from '../text';

function cellContent(cell: ExcelJS.Cell, meta: CellMeta): RawCellContent {
  const v = cell.value;
  if (v === null || v === undefined) return null;
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  if (typeof v === 'string') return protectText(v);
  if (v instanceof Date) return dateToSerial(v);
  if (typeof v === 'object') {
    if ('formula' in v || 'sharedFormula' in v) {
      const f = cell.formula; // для общих формул ExcelJS возвращает уже пересчитанный текст
      return f ? `=${f}` : null;
    }
    if ('richText' in v) return protectText(v.richText.map((p) => p.text).join(''));
    if ('hyperlink' in v) {
      meta.link = v.hyperlink;
      const text = typeof v.text === 'string' ? v.text : (v.text as { richText: { text: string }[] }).richText.map((p) => p.text).join('');
      return protectText(text);
    }
    if ('error' in v) return v.error;
  }
  return String(v);
}

/** Свойства листа, которые одинаково берутся из ExcelJS в обоих путях чтения. */
function sheetExtras(ws: ExcelJS.Worksheet, meta: SheetMeta): void {
  ws.columns?.forEach((col, i) => {
    if (col.width) meta.colWidths.set(i, col.width);
  });
  const merges: string[] = (ws.model as { merges?: string[] }).merges ?? [];
  meta.merges = merges.map((m) => parseRect(m)).filter((r): r is Rect => r !== null);
  // Поле есть в ExcelJS, но отсутствует в его типах.
  const cfs = (ws as unknown as { conditionalFormattings?: { ref: string; rules: unknown }[] }).conditionalFormattings;
  for (const cf of cfs ?? []) {
    for (const part of cf.ref.split(/\s+/)) {
      const rect = parseRect(part);
      if (rect) meta.condFormats.push({ rect, data: JSON.parse(JSON.stringify(cf.rules)) });
    }
  }
  const af = ws.autoFilter;
  if (af) meta.autoFilter = parseRect(typeof af === 'string' ? af : `${af.from}:${af.to}`) ?? undefined;
  const view = ws.views?.[0];
  if (view && view.state === 'frozen') meta.frozen = { rows: view.ySplit ?? 0, cols: view.xSplit ?? 0 };
}

const noteText = (n: ExcelJS.Cell['note']): string | undefined =>
  n === undefined ? undefined : typeof n === 'string' ? n : n.texts?.map((x) => x.text).join('');

/** Имена ExcelJS → пары «имя, адрес»; имена из нескольких областей HyperFormula не поддерживает. */
const namesOf = (book: ExcelJS.Workbook) =>
  ((book.definedNames.model ?? []) as { name: string; ranges: string[] }[])
    .filter((n) => n.ranges.length === 1)
    .map((n) => ({ name: n.name, ref: n.ranges[0] }));

export function buildBook(sheets: SheetInput[], names: { name: string; ref: string }[] = []): Workbook {
  if (sheets.length === 0) sheets.push({ name: t('io.defaultSheet'), cells: [] });
  const wb = Workbook.create(sheets);
  // Именованные диапазоны — в HyperFormula, тогда ссылки в них корректируются при перемещениях.
  for (const dn of names) {
    try {
      wb.hf.addNamedExpression(dn.name, `=${dn.ref}`);
    } catch {
      /* имя не поддерживается HF — пропускаем, это попадёт в список ограничений */
    }
  }
  wb.hf.clearUndoStack();
  return wb;
}

export async function readXlsx(data: ArrayBuffer | Uint8Array): Promise<{ wb: Workbook; losses: string[] }> {
  const zip = await JSZip.loadAsync(data);
  const losses = await lossesOf(zip);
  await normalizePackage(zip);
  let wb: Workbook | null = null;
  try {
    wb = await readXlsxFast(zip);
  } catch {
    wb = null; // необычный файл — читаем полным разбором ExcelJS
  }
  if (wb) return { wb, losses };
  const plain = await JSZip.loadAsync(data);
  await normalizePackage(plain);
  for (const f of Object.keys(plain.files)) {
    if (/^xl\/worksheets\/[^/]+\.xml$/.test(f)) plain.file(f, cleanSheet(await plain.file(f)!.async('string')));
  }
  return { wb: await readXlsxFull(await plain.generateAsync({ type: 'uint8array', compression: 'STORE' })), losses };
}

/** Полный разбор ExcelJS: медленно на больших файлах, но понимает всё, что понимает ExcelJS. */
export async function readXlsxFull(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(data as ArrayBuffer);
  const sheets: SheetInput[] = [];
  book.eachSheet((ws) => {
    const meta = emptyMeta(ws.name);
    const cells: RawCellContent[][] = [];
    ws.eachRow({ includeEmpty: false }, (row, rn) => {
      const r = rn - 1;
      if (row.hidden) (meta.hiddenRows ??= new Set()).add(r);
      if (row.height) meta.rowHeights.set(r, row.height);
      const line: RawCellContent[] = (cells[r] = []);
      row.eachCell({ includeEmpty: false }, (cell, cn) => {
        const c = cn - 1;
        const cm: CellMeta = {};
        // Ячейки-«хвосты» объединения: содержимого нет, стиль сохраняем.
        if (cell.type !== ExcelJS.ValueType.Merge) line[c] = cellContent(cell, cm);
        if (cell.style && Object.keys(cell.style).length) cm.style = JSON.parse(JSON.stringify(cell.style));
        const note = noteText(cell.note);
        if (note !== undefined) cm.note = note;
        if (cell.dataValidation) cm.validation = JSON.parse(JSON.stringify(cell.dataValidation));
        if (Object.keys(cm).length) meta.cells.set(cellKey(r, c), cm);
      });
    });
    for (let r = 0; r < cells.length; r++) cells[r] ??= [];
    sheetExtras(ws, meta);
    sheets.push({ name: ws.name, cells, meta });
  });
  return buildBook(sheets, namesOf(book));
}

const MAX_SHEET_ROWS = 1_048_576;

async function rels(zip: JSZip, part: string): Promise<{ id: string; type: string; target: string }[]> {
  const i = part.lastIndexOf('/');
  const f = zip.file(`${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`);
  if (!f) return [];
  const xml = await f.async('string');
  return [...xml.matchAll(/<Relationship\b([^>]*?)\/?>/g)].map((m) => ({
    id: /\bId="([^"]*)"/.exec(m[1])?.[1] ?? '',
    type: /\bType="([^"]*)"/.exec(m[1])?.[1] ?? '',
    target: unescapeXml(/\bTarget="([^"]*)"/.exec(m[1])?.[1] ?? ''),
  }));
}

/** Адреса из ref="A1" или ref="A1:B3" — ключами styleKey. */
function refKeys(ref: string, out: Set<number>): void {
  const r = parseRect(ref);
  if (!r || (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1) > 10_000) return;
  for (let i = r.r1; i <= r.r2; i++) for (let j = r.c1; j <= r.c2; j++) out.add(styleKey(i, j));
}

/**
 * Быстрый путь: ячейки — сканером XML, остальное — ExcelJS по облегчённой копии без данных.
 * В облегчённый лист попадают только ячейки с примечаниями и ссылками (ExcelJS прикрепляет их
 * к существующим ячейкам) и по одной ячейке-«зонду» на каждый номер стиля — ниже данных.
 * null — файл устроен непривычно, нужен полный разбор.
 */
export async function readXlsxFast(zip: JSZip): Promise<Workbook | null> {
  const wbXml = await zip.file('xl/workbook.xml')?.async('string');
  if (!wbXml) return null;
  const wbRels = await rels(zip, 'xl/workbook.xml');
  const ssRel = wbRels.find((r) => r.type.endsWith('/sharedStrings'));
  const ssXml = ssRel ? await zip.file(resolvePart('xl/workbook.xml', ssRel.target))?.async('string') : undefined;
  const shared = ssXml ? parseSharedStrings(ssXml) : [];

  const scans = new Map<string, { scan: ScannedSheet; probeRow: number; probes: number[] }>();
  for (const m of wbXml.matchAll(/<sheet\b([^>]*?)\/?>/g)) {
    const name = unescapeXml(/\bname="([^"]*)"/.exec(m[1])?.[1] ?? '');
    const rid = /\br:id="([^"]*)"/.exec(m[1])?.[1];
    const rel = wbRels.find((r) => r.id === rid);
    if (!rel || !rel.type.endsWith('/worksheet')) continue; // листы-диаграммы и т. п. ExcelJS тоже пропускает
    const path = resolvePart('xl/workbook.xml', rel.target);
    const raw = await zip.file(path)?.async('string');
    if (raw === undefined) return null;
    const xml = cleanSheet(raw);

    // Ячейки со ссылками и примечаниями — их ExcelJS должен увидеть.
    const keep = new Set<number>();
    for (const h of xml.matchAll(/<hyperlink\b[^>]*?\bref="([^"]+)"/g)) refKeys(h[1], keep);
    for (const r of await rels(zip, path)) {
      if (!r.type.endsWith('/comments')) continue;
      const cx = await zip.file(resolvePart(path, r.target))?.async('string');
      for (const c of cx?.matchAll(/<comment\b[^>]*?\bref="([^"]+)"/g) ?? []) refKeys(c[1], keep);
    }

    const scan = scanSheet(xml, shared, protectText, keep);
    if (!scan) return null;
    const probes = [...new Set(scan.styles.values())];
    const probeRow = scan.maxRow + 2; // номер строки Excel (с 1) первой ячейки-зонда
    if (probeRow + probes.length > MAX_SHEET_ROWS) return null;

    let slim = '<sheetData>';
    let i = 0;
    while (i < scan.kept.length) {
      const r = scan.kept[i].row;
      let rowXml = '';
      for (; i < scan.kept.length && scan.kept[i].row === r; i++) rowXml += scan.kept[i].xml;
      slim += `<row r="${r + 1}">${rowXml}</row>`;
    }
    probes.forEach((s, k) => (slim += `<row r="${probeRow + k}"><c r="A${probeRow + k}" s="${s}"/></row>`));
    slim += '</sheetData>';
    zip.file(path, xml.slice(0, scan.dataStart) + slim + xml.slice(scan.dataEnd));
    scans.set(name, { scan, probeRow, probes });
  }

  const book = new ExcelJS.Workbook();
  await book.xlsx.load((await zip.generateAsync({ type: 'uint8array', compression: 'STORE' })) as unknown as ArrayBuffer);
  const sheets: SheetInput[] = [];
  let ok = true;
  book.eachSheet((ws) => {
    const s = scans.get(ws.name);
    if (!s) {
      ok = false;
      return;
    }
    const meta = emptyMeta(ws.name);
    // Один замороженный объект стиля на номер: писатель всё равно клонирует стили.
    const styleOf = new Map<number, Record<string, unknown>>();
    s.probes.forEach((id, k) => {
      const st = ws.getCell(s.probeRow + k, 1).style;
      if (st && Object.keys(st).length) styleOf.set(id, Object.freeze(JSON.parse(JSON.stringify(st))));
    });
    const cellMeta = (r: number, c: number): CellMeta => {
      const k = cellKey(r, c);
      let cm = meta.cells.get(k);
      if (!cm) meta.cells.set(k, (cm = {}));
      return cm;
    };
    for (const [key, id] of s.scan.styles) {
      const st = styleOf.get(id);
      if (st) cellMeta(Math.floor(key / 16384), key % 16384).style = st;
    }
    for (const { row, col } of s.scan.kept) {
      const cell = ws.getCell(row + 1, col + 1);
      const note = noteText(cell.note);
      if (note !== undefined) cellMeta(row, col).note = note;
      const v = cell.value;
      if (v && typeof v === 'object' && 'hyperlink' in v) cellMeta(row, col).link = v.hyperlink;
    }
    const dvs = (ws as unknown as { dataValidations: { model: Record<string, unknown> } }).dataValidations.model;
    for (const [addr, dv] of Object.entries(dvs)) {
      const p = dv ? parseRect(addr) : null;
      if (p) cellMeta(p.r1, p.c1).validation = JSON.parse(JSON.stringify(dv));
    }
    meta.rowHeights = s.scan.rowHeights;
    meta.hiddenRows = s.scan.hiddenRows;
    sheetExtras(ws, meta);
    sheets.push({ name: ws.name, cells: s.scan.cells, meta });
  });
  return ok ? buildBook(sheets, namesOf(book)) : null;
}

function writeSheet(ws: ExcelJS.Worksheet, wb: Workbook, id: number, m: SheetMeta): void {
  const data = wb.hf.getSheetSerialized(id);
  data.forEach((row, r) =>
    row.forEach((v, c) => {
      if (v === null || v === undefined || v === '') return;
      const cell = ws.getCell(r + 1, c + 1);
      if (typeof v === 'string' && v.startsWith('=')) {
        const result = wb.value(id, r, c);
        cell.value = {
          formula: v.slice(1),
          result: typeof result === 'object' && result !== null ? undefined : (result as number | string | boolean),
        } as ExcelJS.CellFormulaValue;
      } else if (typeof v === 'string' && v.startsWith("'")) {
        cell.value = v.slice(1);
      } else {
        cell.value = v as ExcelJS.CellValue;
      }
    }),
  );
  for (const [k, cm] of m.cells) {
    const [r, c] = parseKey(k);
    const cell = ws.getCell(r + 1, c + 1);
    if (cm.style) cell.style = structuredClone(cm.style) as Partial<ExcelJS.Style>;
    if (cm.note) cell.note = cm.note;
    if (cm.validation) cell.dataValidation = structuredClone(cm.validation) as unknown as ExcelJS.DataValidation;
    if (cm.link && cell.value !== null && typeof cell.value !== 'object') {
      cell.value = { text: String(cell.value), hyperlink: cm.link };
    }
  }
  for (const [c, w] of m.colWidths) ws.getColumn(c + 1).width = w;
  for (const r of m.hiddenRows ?? []) ws.getRow(r + 1).hidden = true;
  for (const [r, h] of m.rowHeights) ws.getRow(r + 1).height = h;
  for (const r of m.merges) ws.mergeCells(rectToA1(r));
  for (const cf of m.condFormats) {
    ws.addConditionalFormatting({ ref: rectToA1(cf.rect), rules: cf.data as ExcelJS.ConditionalFormattingRule[] });
  }
  if (m.autoFilter) ws.autoFilter = rectToA1(m.autoFilter);
  if (m.frozen) ws.views = [{ state: 'frozen', xSplit: m.frozen.cols, ySplit: m.frozen.rows }];
}

export async function writeXlsx(wb: Workbook): Promise<Uint8Array> {
  const book = new ExcelJS.Workbook();
  for (const id of wb.order) {
    const m = wb.meta.get(id)!;
    writeSheet(book.addWorksheet(m.name), wb, id, m);
  }
  for (const name of wb.hf.listNamedExpressions()) {
    const f = wb.hf.getNamedExpressionFormula(name);
    if (f && !f.includes('#REF!')) book.definedNames.add(f.replace(/^=/, ''), name);
  }
  const buf = await book.xlsx.writeBuffer();
  return new Uint8Array(buf as ArrayBuffer);
}
