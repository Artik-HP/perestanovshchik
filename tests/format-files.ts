// Файлы всех видов, которые умеет сохранять 1С/BAS, с одной и той же таблицей внутри.
import { deflateSync } from 'node:zlib';
import ExcelJS from 'exceljs';
import iconv from 'iconv-lite';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import * as cptable from 'xlsx/dist/cpexcel.full.mjs';

XLSX.set_cptable(cptable);

export type Row = (string | number | Date | null)[];
const HEAD = ['Артикул', 'Товар', 'Цена', 'Остаток', 'Магазин', 'Дата'];

/** Таблица магазина: артикулы с нулями, украинские буквы, дробные цены, пустые остатки, даты, повтор. */
export function shop(store: string, stock: number, blanks = true): Row[] {
  const names = ['Сукня «Їжачок»', 'Чай', 'Кофе', 'Ґудзики & нитки', 'Молоко <1 л>', 'Хліб', 'Сир', 'Чай'];
  return [
    HEAD,
    ...names.map((name, i): Row => [
      `00${101 + i}`, name, 1012.5 + i * 100, blanks && i % 4 === 3 ? null : stock + i, store, new Date(Date.UTC(2026, 2, 5 + i)),
    ]),
  ];
}

const two = (n: number) => String(n).padStart(2, '0');
/** Как 1С показывает значение на экране: «1 012,50», «05.03.2026». */
export function shown(v: Row[number], col = 0): string {
  if (v === null) return '';
  if (v instanceof Date) return `${two(v.getUTCDate())}.${two(v.getUTCMonth() + 1)}.${v.getUTCFullYear()}`;
  if (typeof v !== 'number') return v;
  return col === 2 ? v.toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+,)/g, '\u00a0') : String(v);
}
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Обычный файл Excel — образец, с которым сравниваются остальные. */
export async function plainXlsx(rows: Row[]): Promise<Uint8Array> {
  const b = new ExcelJS.Workbook();
  const ws = b.addWorksheet('Лист');
  ws.addRows(rows);
  ws.getColumn(3).numFmt = '#,##0.00';
  ws.getColumn(6).numFmt = 'dd.mm.yyyy';
  return new Uint8Array((await b.xlsx.writeBuffer()) as ArrayBuffer);
}

/** Excel2007 так, как его пишет 1С: пустой рисунок, колонтитул-картинка, примечания, выключенные начертания. */
export async function xlsx1c(rows: Row[], oldPlatform = false): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await plainXlsx(rows));
  const text = (p: string) => zip.file(p)!.async('string');
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
  zip.file('xl/drawings/drawing1.xml', '<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>');
  zip.file('xl/drawings/vmlDrawingHF1.vml', '<xml xmlns:v="urn:schemas-microsoft-com:vml"></xml>');
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', `<Relationships xmlns="${P}"><Relationship Id="rId1" Type="${R}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="${R}/vmlDrawing" Target="../drawings/vmlDrawingHF1.vml"/></Relationships>`);
  zip.file('xl/worksheets/sheet1.xml', (await text('xl/worksheets/sheet1.xml'))
    .replace('</worksheet>', `<drawing xmlns:r="${R}" r:id="rId1"/><legacyDrawingHF xmlns:r="${R}" r:id="rId2"/></worksheet>`));
  zip.file('xl/styles.xml', (await text('xl/styles.xml')).replace(/<font>/g, '<font><b val="false"/><i val="false"/><strike val="false"/><u val="none"/>'));
  zip.remove('docProps/app.xml');
  if (oldPlatform) {
    zip.file('xl/SharedStrings.xml', await text('xl/sharedStrings.xml'));
    zip.remove('xl/sharedStrings.xml');
  }
  return zip.generateAsync({ type: 'uint8array' });
}

const sheetjs = (rows: Row[], bookType: 'biff5' | 'biff8' | 'ods'): Uint8Array => {
  const ws = XLSX.utils.aoa_to_sheet(rows.map((r) => r.map((v, c) => (v instanceof Date ? { t: 'n', v: v.getTime() / 86_400_000 + 25_569, z: 'dd.mm.yyyy' } : c === 2 && typeof v === 'number' ? { t: 'n', v, z: '#,##0.00' } : v))));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Лист');
  const out = Buffer.from(XLSX.write(wb, { type: 'array', bookType, codepage: 1251 } as XLSX.WritingOptions) as ArrayBuffer);
  // Библиотека пишет в Excel 95 кириллицу подчёркиваниями; Excel и 1С — в кодировке системы. Ставим байты сами.
  if (bookType === 'biff5') rows.forEach((row, r) => row.forEach((v, c) => {
    if (typeof v !== 'string') return;
    const label = out.indexOf(Buffer.from([4, 2, 8 + v.length, 0, r, 0, c, 0])); // запись Label: строка, столбец, стиль, длина
    iconv.encode(v, 'win1251').copy(out, label + 12);
  }));
  const at = bookType === 'biff5' ? out.indexOf('\x04____', 0, 'latin1') : -1;
  if (at >= 0) iconv.encode('Лист', 'win1251').copy(out, at + 1);
  const cp = bookType === 'biff5' ? out.indexOf(Buffer.from([0x42, 0, 2, 0, 0xe4, 4])) : -1;
  if (cp >= 0) out[cp + 4] = 0xe3; // 1252 → 1251
  return out;
};

export function html(rows: Row[], v: 3 | 4 | 5): Uint8Array {
  const body = rows.map((r) => r.map((x, c) => esc(shown(x, c)).replace(/\u00a0/g, '&nbsp;')));
  if (v === 3) {
    const s = `<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 3.2//EN">\r\n<HTML><HEAD><META HTTP-EQUIV=Content-Type CONTENT="text/html; charset=windows-1251"><TITLE>Звіт</TITLE></HEAD>\r\n<BODY><TABLE BORDER=1 CELLSPACING=0>${body
      .map((r) => `<TR VALIGN=TOP>${r.map((x) => `<TD ALIGN=LEFT><FONT FACE="Arial">${x || '<BR>'}</FONT></TD>`).join('\r\n')}</TR>`).join('\r\n')}</TABLE></BODY></HTML>`;
    return iconv.encode(s, 'win1251');
  }
  const doctype = v === 4 ? '<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.01 Transitional//EN">' : '<!DOCTYPE html>';
  const meta = v === 4 ? '<META HTTP-EQUIV="Content-Type" CONTENT="text/html; CHARSET=utf-8">' : '<meta charset="utf-8">';
  return Buffer.from(`\ufeff${doctype}<html><head>${meta}<style type="text/css">td > span { color: red }</style></head><body><table style="width:100%"><col width="80"><tbody>${body
    .map((r) => `<tr class="R0">${r.map((x) => `<td class="R0C0"><span style="white-space:nowrap">${x}</span></td>`).join('\n')}</tr>`).join('\n')}</tbody></table></body></html>`);
}

export async function docx(rows: Row[]): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr/>${rows
    .map((r) => `<w:tr><w:trPr/>${r.map((x, c) => `<w:tc><w:tcPr><w:tcW w:w="100"/></w:tcPr><w:p>${x === null ? '' : `<w:r><w:rPr><w:b w:val="false"/></w:rPr><w:t xml:space="preserve">${esc(shown(x, c))}</w:t></w:r>`}</w:p></w:tc>`).join('')}</w:tr>`)
    .join('')}</w:tbl><w:p/><w:sectPr/></w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

export const txt = (rows: Row[], enc: 'win1251' | 'utf8'): Uint8Array => {
  const s = rows.map((r) => r.map((x, c) => shown(x, c)).join('\t')).join('\r\n');
  return enc === 'utf8' ? Buffer.from(`\ufeff${s}`) : iconv.encode(s, 'win1251');
};

/** Табличный документ 8.x: заголовок и скобочная запись; числа в ячейках — готовым текстом, как в отчётах. */
export function mxl8(rows: Row[], merges: [number, number, number, number][] = []): Uint8Array {
  const q = (s: string) => `"${s.replaceAll('"', '""')}"`;
  const body = rows.map((r, i) => {
    const cells = r.map((x, c) => [c, shown(x, c)] as const).filter(([, s]) => s);
    return `${i},0,${cells.length},${cells.map(([c, s]) => `${c},\n{16,1,{1,1,{"uk",${q(s)}}}}`).join(',')}`;
  });
  const zero = '{"00000000-0000-0000-0000-000000000000"}';
  const s = `{8,1,12,{"#","",0,1,"#","Українська","Українська",0},{128,72},{0},0,${'{0,0},'.repeat(6)}0,0,${rows.length},${body.join(',')},{6,0,00000000-0000-0000-0000-000000000000,0},${rows.length},0,0,0,0,0,0,0,0,{${[merges.length, ...merges.map((m) => `{${m.join(',')},0}`)].join(',')}},{0},{0},{0},"",{0},{0,-1,-1,-1,-1,${zero}},0,0}`;
  return Buffer.concat([Buffer.from('MOXCEL\0', 'latin1'), Buffer.from([8, 0, 1, 0, 12, 0, 0, 0, 0]).subarray(0, 6), Buffer.from('\ufeff' + s)]);
}

/** Табличный документ 7.7 (двоичный, cp1251); версия 7 — с двумя добавочными байтами в свойствах ячейки. */
export function mxl7(rows: Row[], version: 6 | 7, merges: [number, number, number, number][] = []): Uint8Array {
  const out: Buffer[] = [];
  const u16 = (n: number) => { const b = Buffer.alloc(2); b.writeUInt16LE(n); out.push(b); };
  const i32 = (n: number) => { const b = Buffer.alloc(4); b.writeInt32LE(n); out.push(b); };
  const cell = (text = '') => {
    const b = Buffer.alloc(version === 7 ? 32 : 30);
    b.writeUInt32LE(text ? 0x80000000 : 0);
    out.push(b);
    if (!text) return;
    const s = iconv.encode(text, 'win1251');
    out.push(Buffer.from(s.length < 255 ? [s.length] : [255, s.length & 255, s.length >> 8]), s);
  };
  const dict = <T>(items: [number, T][], write: (x: T) => void) => {
    u16(items.length);
    items.forEach(([k]) => i32(k));
    u16(items.length);
    items.forEach(([, x]) => write(x));
  };
  const head = Buffer.alloc(25);
  head.write('MOXCEL\0', 'latin1');
  head[11] = version;
  out.push(head);
  cell();
  dict([[0, 0]], () => out.push(Buffer.alloc(60)));
  dict([], () => undefined);
  cell();
  cell();
  dict([], () => undefined);
  dict(rows.map((r, i) => [i, r]), (r) => {
    cell();
    dict(r.map((x, c): [number, string] => [c, shown(x, c)]).filter(([, s]) => s), (s) => cell(s));
  });
  u16(0);
  u16(merges.length);
  merges.forEach((m) => m.forEach(i32));
  return Buffer.concat(out);
}

/** PDF с рамками; для PDF/A — метаданные нужной части стандарта, для A-3 ещё и вложенный файл. */
export function pdf(rows: Row[], part: 0 | 1 | 2 | 3 = 0): Uint8Array {
  const hex = (s: string) => [...s].map((ch) => ch.charCodeAt(0).toString(16).padStart(4, '0')).join('');
  const W = [60, 130, 70, 60, 70, 80];
  const X = W.reduce((a, w) => [...a, a.at(-1)! + w], [40]);
  const top = 780;
  const H = 18;
  const draw: string[] = [];
  rows.forEach((r, i) => r.forEach((v, c) => {
    if (v !== null) draw.push(`BT /F1 9 Tf 1 0 0 1 ${X[c] + 3} ${top - H * i - 12} Tm <${hex(shown(v, c))}> Tj ET`);
  }));
  for (let i = 0; i <= rows.length; i++) draw.push(`${X[0]} ${top - H * i} ${X.at(-1)! - X[0]} 0.7 re f`);
  for (const x of X) draw.push(`${x} ${top - H * rows.length} 0.7 ${H * rows.length} re f`);
  const objects: Buffer[] = [];
  const obj = (s: string | Buffer<ArrayBufferLike>) => objects.push(Buffer.isBuffer(s) ? s : Buffer.from(s, 'latin1'));
  const stream = (dict: string, data: string, zip = part !== 1) => {
    const d: Uint8Array = zip ? deflateSync(Buffer.from(data)) : Buffer.from(data);
    obj(Buffer.concat([Buffer.from(`<<${dict}/Length ${d.length}${zip ? '/Filter/FlateDecode' : ''}>>\nstream\n`), d, Buffer.from('\nendstream')]));
  };
  obj(`<</Type/Catalog/Pages 2 0 R${part ? '/Metadata 8 0 R' : ''}${part === 3 ? '/AF[9 0 R]/Names<</EmbeddedFiles<</Names[(a.xml)9 0 R]>>>>' : ''}>>`);
  obj('<</Type/Pages/Kids[3 0 R]/Count 1>>');
  obj('<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>');
  stream('', draw.join('\n'));
  obj('<</Type/Font/Subtype/Type0/BaseFont/ArialMT/Encoding/Identity-H/DescendantFonts[6 0 R]/ToUnicode 7 0 R>>');
  obj('<</Type/Font/Subtype/CIDFontType2/BaseFont/ArialMT/CIDSystemInfo<</Registry(Adobe)/Ordering(Identity)/Supplement 0>>/DW 500/FontDescriptor<</Type/FontDescriptor/FontName/ArialMT/Flags 32/FontBBox[0 -200 1000 900]/ItalicAngle 0/Ascent 900/Descent -200/CapHeight 700/StemV 80>>>>');
  stream('', `/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /U def /CMapType 2 def 1 begincodespacerange <0000> <ffff> endcodespacerange 1 beginbfrange <0000> <ffff> <0000> endbfrange endcmap end end`);
  if (part) stream('/Type/Metadata/Subtype/XML', `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" pdfaid:part="${part}" pdfaid:conformance="B"/></rdf:RDF></x:xmpmeta>`, false);
  if (part === 3) {
    obj('<</Type/Filespec/F(a.xml)/AFRelationship/Data/EF<</F 10 0 R>>>>');
    stream('/Type/EmbeddedFile', '<data/>');
  }
  const chunks = [Buffer.from(`%PDF-${part === 1 ? '1.4' : '1.7'}\n%\xe2\xe3\xcf\xd3\n`, 'latin1')];
  const at: number[] = [];
  let size = chunks[0].length;
  const push = (b: Buffer<ArrayBuffer>) => { chunks.push(b); size += b.length; };
  objects.forEach((o, i) => { at.push(size); push(Buffer.concat([Buffer.from(`${i + 1} 0 obj\n`), o, Buffer.from('\nendobj\n')])); });
  push(Buffer.from(`xref\n0 ${at.length + 1}\n0000000000 65535 f \n${at.map((n) => `${String(n).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<</Size ${at.length + 1}/Root 1 0 R/ID[<00><00>]>>\nstartxref\n${size}\n%%EOF`));
  return Buffer.concat(chunks);
}

/** Все пункты списка «Тип файла» из окна сохранения 1С/BAS. */
export const FORMATS: { title: string; ext: string; make: (rows: Row[]) => Uint8Array | Promise<Uint8Array> }[] = [
  { title: 'Табличный документ (*.mxl)', ext: 'mxl', make: (r) => mxl8(r) },
  { title: 'HTML (*.htm)', ext: 'htm', make: (r) => html(r, 4) },
  { title: 'PDF (*.pdf)', ext: 'pdf', make: (r) => pdf(r) },
  { title: 'PDF/A-1 (*.pdf)', ext: 'pdf', make: (r) => pdf(r, 1) },
  { title: 'PDF/A-2 (*.pdf)', ext: 'pdf', make: (r) => pdf(r, 2) },
  { title: 'PDF/A-3 (*.pdf)', ext: 'pdf', make: (r) => pdf(r, 3) },
  { title: 'Лист Excel (*.xls)', ext: 'xls', make: (r) => sheetjs(r, 'biff8') },
  { title: 'Excel2007 (*.xlsx)', ext: 'xlsx', make: (r) => xlsx1c(r) },
  { title: 'Excel2007 старой платформы (*.xlsx)', ext: 'xlsx', make: (r) => xlsx1c(r, true) },
  { title: 'ODF (*.ods)', ext: 'ods', make: (r) => sheetjs(r, 'ods') },
  { title: 'Word2007 (*.docx)', ext: 'docx', make: docx },
  { title: 'Текст ANSI (*.txt)', ext: 'txt', make: (r) => txt(r, 'win1251') },
  { title: 'Текст UTF-8 (*.txt)', ext: 'txt', make: (r) => txt(r, 'utf8') },
  { title: 'Табличный документ v7.7 (*.mxl)', ext: 'mxl', make: (r) => mxl7(r, 6) },
  { title: 'Табличный документ v7.7, версия 7 (*.mxl)', ext: 'mxl', make: (r) => mxl7(r, 7) },
  { title: 'Excel95 (*.xls)', ext: 'xls', make: (r) => sheetjs(r, 'biff5') },
  { title: 'Excel97 (*.xls)', ext: 'xls', make: (r) => sheetjs(r, 'biff8') },
  { title: 'HTML3 (*.htm)', ext: 'htm', make: (r) => html(r, 3) },
  { title: 'HTML4 (*.htm)', ext: 'htm', make: (r) => html(r, 4) },
  { title: 'HTML5 (*.htm)', ext: 'htm', make: (r) => html(r, 5) },
];
