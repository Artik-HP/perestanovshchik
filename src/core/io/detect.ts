// Формат файла — по содержимому. Расширение подсказывает только там, где байты неоднозначны:
// «отчёт.xls» из 1С и с сайтов часто оказывается HTML, а .mxl бывает двух несовместимых видов.
import JSZip from 'jszip';
import { OpError } from '../errors';

export type FileFormat = 'xlsx' | 'xls' | 'ods' | 'mxl8' | 'mxl7' | 'pdf' | 'docx' | 'html' | 'text';

const latin = (b: Uint8Array, from: number, to: number) => Buffer.from(b.buffer, b.byteOffset, b.byteLength).toString('latin1', from, to);

export async function detectFormat(bytes: Uint8Array, ext: string): Promise<FileFormat> {
  if (bytes.length === 0) {
    if (ext === '.csv' || ext === '.txt') return 'text';
    throw new OpError('emptyFile');
  }
  const head = latin(bytes, 0, 4096);
  if (head.startsWith('PK')) {
    const zip = await JSZip.loadAsync(bytes);
    const names = Object.keys(zip.files).map((f) => f.replace(/\\/g, '/').replace(/^\/+/, '').toLowerCase());
    if (names.includes('word/document.xml')) return 'docx';
    if (names.includes('xl/workbook.bin')) return 'xls';
    if (names.some((n) => n.startsWith('xl/'))) return 'xlsx';
    if (names.includes('content.xml')) return 'ods';
    throw new OpError('unsupportedFile', { ext });
  }
  if (head.startsWith('MOXCEL')) return bytes[11] === 6 || bytes[11] === 7 ? 'mxl7' : 'mxl8';
  if (head.slice(0, 1024).includes('%PDF-')) return 'pdf';
  if (head.startsWith('\xd0\xcf\x11\xe0')) {
    // Имена потоков внутри OLE-контейнера записаны в UTF-16.
    const all = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const has = (s: string) => all.includes(Buffer.from(s, 'utf16le'));
    if (has('EncryptedPackage')) throw new OpError('encryptedFile');
    if (has('Workbook') || has('Book')) return 'xls';
    throw new OpError('unsupportedFile', { ext });
  }
  // Excel 95 и старше умел писать поток BIFF без контейнера.
  if (bytes[0] === 0x09 && [0x00, 0x02, 0x04, 0x08].includes(bytes[1]) && bytes[3] === 0) return 'xls';
  const text = head.includes('\0') ? head.replaceAll('\0', '') : head;
  if (ext !== '.csv' && /<\?mso-application|urn:schemas-microsoft-com:office:spreadsheet"[\s\S]*<(?:\w+:)?Worksheet\b/i.test(text)) return 'xls';
  if (/^(?:\xef\xbb\xbf|\xff\xfe)?\s*<(?:!doctype\s+html|html|head|meta|table|\?xml[\s\S]*?<html)\b/i.test(text)) return 'html';
  if (['.csv', '.txt'].includes(ext)) return 'text';
  if (['.htm', '.html'].includes(ext)) return 'html';
  throw new OpError('unsupportedFile', { ext });
}
