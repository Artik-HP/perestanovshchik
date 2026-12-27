// Единая точка чтения: любой поддерживаемый файл → книга, предупреждения о потерях и пометки.
import { OpError } from '../errors';
import { t } from '../i18n';
import type { Workbook } from '../workbook';
import { readCsv } from './csv';
import { detectFormat } from './detect';
import { readLegacy } from './legacy';
import { readDocx, readHtml } from './markup';
import { readMxl7, readMxl8 } from './mxl';
import { readPdf } from './pdf';
import type { TextGrid } from './text-grid';
import { buildBook, readXlsx } from './xlsx';

export interface OpenedBook {
  wb: Workbook;
  losses: string[];
  notes: string[];
}

/** Имя листа из имени файла: Excel не допускает []:*?/\, апостроф по краям и больше 31 знака. */
export function sheetNameOf(fileName: string): string {
  return fileName.replace(/[[\]:*?/\\]/g, ' ').slice(0, 31).replace(/^['\s]+|['\s]+$/g, '') || t('io.defaultSheet');
}

export async function readTable(bytes: Uint8Array, baseName: string, ext: string): Promise<OpenedBook> {
  const format = await detectFormat(bytes, ext);
  const name = sheetNameOf(baseName);
  const single = (grid: TextGrid, ...notes: string[]): OpenedBook => {
    if (grid.empty) throw new OpError('noTable');
    return { wb: buildBook([grid.finish()]), losses: [], notes };
  };
  switch (format) {
    case 'xlsx':
      return { ...(await readXlsx(bytes)), notes: [] };
    case 'xls':
    case 'ods': {
      const { sheets, names, macros } = readLegacy(bytes);
      return { wb: buildBook(sheets, names), losses: macros ? [t('io.loss.vba')] : [], notes: [t('io.note.legacy')] };
    }
    case 'mxl8':
      return single(readMxl8(bytes, name), t('io.note.mxl'));
    case 'mxl7':
      return single(readMxl7(bytes, name), t('io.note.mxl'));
    case 'html':
      return single(readHtml(bytes, name), t('io.note.values'));
    case 'docx':
      return single(await readDocx(bytes, name), t('io.note.values'));
    case 'pdf': {
      const { grid, pages } = await readPdf(bytes, name);
      return single(grid, t('io.note.pdf', { n: pages }));
    }
    case 'text': {
      const r = readCsv(bytes, name);
      const delim = r.delimiter === ';' ? 'semicolon' : r.delimiter === ',' ? 'comma' : 'tab';
      const kind = ext === '.csv' ? 'CSV' : 'TXT';
      return { wb: r.wb, losses: [], notes: [t('io.csvInfo', { kind, enc: t(`enc.${r.encoding}`), delim: t(`delim.${delim}`) })] };
    }
  }
}
