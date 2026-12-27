// Приводит архив xlsx к виду, который понимает ExcelJS.
//
// 1С и BAS пишут книги, верные по стандарту, но непривычные: xl/SharedStrings.xml с большой буквы,
// пустой рисунок на каждом листе, колонтитул vmlDrawingHF1.vml, <b val="false"/>. ExcelJS на них падает
// («reading 'anchors'») или искажает оформление. Рисунки и таблицы программа всё равно не сохраняет
// (о них предупреждает detectLosses), поэтому ссылки на них просто убираем.
import type JSZip from 'jszip';

const MAIN_NS = /\sxmlns:([\w.-]+)="(?:http:\/\/schemas\.openxmlformats\.org\/spreadsheetml\/2006\/main|http:\/\/purl\.oclc\.org\/ooxml\/spreadsheetml\/main)"/;
const REL_NS = /\sxmlns:([\w.-]+)="(?:http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships|http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships)"/;

/** Путь внутри архива по ссылке из .rels (относительной или от корня). */
export function resolvePart(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const p of target.split('/')) {
    if (p === '..') parts.pop();
    else if (p !== '.') parts.push(p);
  }
  return parts.join('/');
}

/** <x:row> → <row>, d3p1:id → r:id: разборщики ждут обычные префиксы. */
function plainPrefixes(xml: string): string {
  const head = xml.slice(0, 4000);
  const main = MAIN_NS.exec(head)?.[1];
  if (main) xml = xml.replaceAll(`<${main}:`, '<').replaceAll(`</${main}:`, '</');
  const rel = REL_NS.exec(head)?.[1];
  if (rel && rel !== 'r') xml = xml.replaceAll(` ${rel}:id="`, ' r:id="');
  return xml;
}

const SHEET_PARTS = /<(drawing|legacyDrawing|legacyDrawingHF|picture)\b[^>]*?\/>|<tableParts\b[^>]*?(?:\/>|>[\s\S]*?<\/tableParts>)/g;

/** Лист без ссылок на рисунки и таблицы. Ячейки не трогаем: их может быть миллион. */
export function cleanSheet(xml: string): string {
  xml = plainPrefixes(xml);
  const end = xml.lastIndexOf('</sheetData>');
  const from = end >= 0 ? end : Math.max(0, xml.search(/<sheetData\s*\/>/));
  return xml.slice(0, from) + xml.slice(from).replace(SHEET_PARTS, '');
}

export async function normalizePackage(zip: JSZip): Promise<void> {
  const text = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  const move = async (from: string, to: string) => {
    if (from === to) return;
    zip.file(to, await zip.file(from)!.async('uint8array'));
    zip.remove(from);
  };

  // Пути: «\» вместо «/», ведущий «/», другой регистр букв.
  const canonical = ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml', 'xl/styles.xml'];
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir) continue;
    const clean = name.replace(/\\/g, '/').replace(/^\/+/, '');
    await move(name, canonical.find((c) => c.toLowerCase() === clean.toLowerCase()) ?? clean);
  }
  const lower = new Map(Object.keys(zip.files).map((f) => [f.toLowerCase(), f]));

  for (const relName of Object.keys(zip.files).filter((f) => /^xl\/(?:_rels\/workbook\.xml|worksheets\/_rels\/[^/]+\.xml)\.rels$/i.test(f))) {
    const base = relName.replace(/_rels\/([^/]+)\.rels$/i, '$1');
    const isSheet = /^xl\/worksheets\//i.test(base);
    const xml = await text(relName);
    let out = '';
    let at = 0;
    for (const m of xml.matchAll(/<(?:[\w.-]+:)?Relationship\b[^>]*?(?:\/>|>\s*<\/(?:[\w.-]+:)?Relationship>)/g)) {
      out += xml.slice(at, m.index);
      at = m.index + m[0].length;
      const type = /\bType="([^"]*)"/.exec(m[0])?.[1] ?? '';
      if (isSheet && /\/(?:drawing|vmlDrawing|image|table)$/.test(type)) continue;
      const target = /\bTarget="([^"]*)"/.exec(m[0])?.[1] ?? '';
      if (/\bTargetMode="External"/.test(m[0]) || type.endsWith('/hyperlink')) {
        out += m[0];
        continue;
      }
      const wanted = resolvePart(base, target.replace(/\\/g, '/'));
      let part = lower.get(wanted.toLowerCase());
      if (!part) {
        // Ссылка в никуда. Для книги это не мешает, а примечания ExcelJS без части не переживёт.
        if (!isSheet) out += m[0];
        continue;
      }
      if (isSheet && type.endsWith('/comments') && !/^xl\/comments\d+\.xml$/.test(part)) {
        let n = 1;
        while (zip.file(`xl/comments${n}.xml`)) n++;
        await move(part, `xl/comments${n}.xml`);
        lower.delete(part.toLowerCase());
        part = `xl/comments${n}.xml`;
        lower.set(part, part);
      }
      const rel = isSheet ? `../${part.replace(/^xl\//, '')}` : part.replace(/^xl\//, '');
      out += m[0].replace(/\bTarget="[^"]*"/, () => `Target="${rel}"`);
    }
    zip.file(relName, out + xml.slice(at));
  }

  for (const f of Object.keys(zip.files)) if (/^xl\/(?:drawings|media|charts|tables)\//i.test(f)) zip.remove(f);
  for (const f of ['xl/workbook.xml', 'xl/sharedStrings.xml', 'xl/styles.xml']) {
    if (!zip.file(f)) continue;
    const xml = await text(f);
    let next = plainPrefixes(xml);
    // ExcelJS смотрит только на наличие тега и считает <b val="false"/> жирным шрифтом.
    if (f === 'xl/styles.xml') next = next.replace(/<(?:b|i|strike|outline|shadow|condense|extend)\s+val="(?:false|0)"\s*\/>|<u\s+val="none"\s*\/>/g, '');
    if (next !== xml) zip.file(f, next);
  }
}
