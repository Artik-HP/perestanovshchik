// Аудит форматов: каждый тип файла из окна сохранения 1С/BAS открывается с теми же данными, что и Excel,
// и на нём работают ВСЕ операции программы — с тем же итогом, что на обычном файле Excel.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { History } from '../src/core/history';
import { readTable } from '../src/core/io/open';
import { writeXlsx } from '../src/core/io/xlsx';
import { OPERATIONS } from '../src/core/ops/registry';
import { CoreService } from '../src/service/service';
import type { DocInfo } from '../src/service/types';
import { docx, FORMATS, html, mxl7, mxl8, pdf, plainXlsx, shop, xlsx1c, type Row } from './format-files';
import { snapshot } from './helpers';

const dir = mkdtempSync(join(tmpdir(), 'perest-formats-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));
const open = (bytes: Uint8Array, ext: string) => readTable(bytes, 'Лист', `.${ext}`);
const values = (o: { wb: Awaited<ReturnType<typeof open>>['wb'] }) => snapshot(o.wb).map(({ name, cells }) => ({ name, cells }));
const fixture = (name: string) => new Uint8Array(readFileSync(resolve('tests/fixtures', name)));

/** По одному вызову на каждую операцию каталога. Лист «Другой» создаёт подготовительный шаг. */
const CALLS: Record<string, unknown> = {
  moveColumns: { columns: ['Цена', 'Дата'], target: 'start' },
  moveRows: { rows: [{ from: 2, to: 3 }], target: { after: 6 } },
  moveRange: { from: 'A2:B3', to: 'H2' },
  swapRanges: { a: 'A2:F2', b: 'A5:F5' },
  reorderColumns: { preset: 'reverse' },
  sortRows: { keys: [{ column: 'Товар' }, { column: 'Цена', descending: true }] },
  reverseRows: {},
  moveRowsByCondition: { conditions: [{ column: 'Цена', op: 'gt', value: 1300 }, { column: 'Остаток', op: 'notEmpty' }], to: { sheet: 'Дорогие' } },
  transpose: { range: 'A1:F4', to: 'A20' },
  moveSheet: { sheet: 'Другой', position: 1 },
  copyRange: { from: 'A1:F3', to: 'H1' },
  transferByKey: { sheet: 'Другой', from: 'Лист', key: 'Артикул', columns: ['Остаток', 'Дата'], fill: 'all' },
  moveValuesBetweenColumns: { from: 'Цена', to: 'Остаток', fill: 'empty' },
  moveRowsByKey: { key: 'Артикул', other: 'Другой', when: 'present', to: 'end' },
  orderRowsLike: { key: 'Артикул', like: 'Другой' },
  appendRows: { sheet: 'Другой', from: 'Лист', uniqueBy: 'Артикул' },
  groupRows: { column: 'Товар' },
  splitByColumn: { column: 'Товар' },
  packColumn: { columns: ['Остаток'] },
  moveDuplicates: { key: 'Товар', to: { sheet: 'Повторы' } },
  moveBlankRows: { sheet: 'Другой' },
  moveRowsToSheet: { rows: [3, 5], to: { sheet: 'Выбранные' } },
  splitByCount: { count: 3 },
  fillDown: { columns: ['Остаток'] },
  redistributeStock: { from: 'Остаток', targets: ['Т9'], stock: { mode: 'fixed', amount: 2 } },
  selectiveMove: { ranges: ['A2:F9'], kind: 'number', to: 'H2' },
  moveEveryNth: { step: 3, to: { sheet: 'Каждая третья' } },
  moveTopRows: { column: 'Остаток', count: 5, to: { sheet: 'Лидеры' } },
  moveRowsByText: { text: 'Товар 3', exact: true, to: 'end' },
  moveColumnsToSheet: { columns: ['Остаток'], to: { sheet: 'Столбцы' } },
  moveBlankColumns: { sheet: 'Лист', to: 'start' },
  copySheet: { sheet: 'Лист' },
  collectSheets: {},
  splitColumn: { column: 'Товар' },
  joinColumns: { columns: ['Артикул', 'Товар'], separator: ' — ' },
  wrapList: { column: 'Товар', parts: 3 },
  columnsToRows: { columns: ['Остаток', 'Т9'], nameTitle: 'Магазин', valueTitle: 'Штук' },
  rowsToColumns: { rows: ['Артикул'], column: 'Товар', values: 'Остаток' },
  combineRows: { key: ['Товар'], sum: ['Остаток'] },
  mixRows: { sheet: 'Лист' },
  moveRandomRows: { count: 3, to: { sheet: 'Проверка' } },
  moveRowsNear: { text: 'Кофе', near: 'Хліб' },
  moveRowsBetween: { from: 'Кофе', to: { sheet: 'Раздел' } },
  dealRows: { parts: 3 },
  spaceRows: { every: 2 },
  orderColumnsLike: { like: 'Другой' },
  sortColumnsByTotal: { columns: ['Остаток', 'Т9'], descending: false },
  moveColumnsByText: { text: 'Остаток', target: 'start' },
  stackColumns: { columns: ['Т9'], under: 'Остаток' },
  swapValues: { a: 'Цена', b: 'Остаток' },
  shiftValues: { columns: ['Остаток'], by: 2 },
  splitToRows: { column: 'Товар', separator: ' ' },
  insertTotals: { column: 'Товар', sum: ['Остаток'] },
  columnsToSheets: { columns: ['Остаток', 'Т9'], keep: ['Товар'] },
  sheetsSideBySide: {},
  orderSheets: { preset: 'reverse' },
};

type Outcome = Record<string, unknown>;
async function runAll(bytes: Uint8Array, ext: string): Promise<Outcome> {
  const { wb } = await open(bytes, ext);
  const h = new History(wb);
  // Второй лист, пустая строка на нём и столбец «Т9» — чтобы было что делать каждой операции.
  h.execute('', [{ op: 'moveRowsToSheet', params: { rows: [5, 3, 7], to: { sheet: 'Другой' }, copy: true } }]);
  h.execute('', [{ op: 'moveRange', params: { sheet: 'Другой', from: 'Другой!A4:F4', to: 'Другой!A6' } }]);
  h.execute('', [{ op: 'copyRange', params: { from: 'D1:D4', to: 'G1' } }]);
  wb.hf.setCellContents({ sheet: wb.sheetId('Лист'), row: 0, col: 6 }, 'Т9');
  const before = snapshot(wb);
  const out: Outcome = {};
  for (const op of OPERATIONS) {
    try {
      h.execute(op.name, [{ op: op.name, params: CALLS[op.name] }]);
    } catch (e) {
      out[op.name] = `ошибка: ${(e as Error).message}`;
      expect(snapshot(wb), `${op.name}: откат`).toEqual(before);
      continue;
    }
    const after = values({ wb });
    out[op.name] = after;
    h.undo();
    expect(snapshot(wb), `${op.name}: отмена`).toEqual(before);
    h.redo();
    expect(values({ wb }), `${op.name}: повтор`).toEqual(after);
    h.undo();
  }
  return out;
}

let sample: Awaited<ReturnType<typeof values>>;
let outcomes: Outcome;
beforeAll(async () => {
  const bytes = await plainXlsx(shop('Т1', 20));
  sample = values(await open(bytes, 'xlsx'));
  outcomes = await runAll(bytes, 'xlsx');
});

it('аудит охватывает каждую операцию каталога, и каждая на образце действительно выполняется', () => {
  expect(Object.keys(CALLS).sort()).toEqual(OPERATIONS.map((o) => o.name).sort());
  const start = JSON.stringify(sample[0].cells);
  for (const [name, r] of Object.entries(outcomes)) {
    expect(typeof r, `${name}: ${String(r)}`).not.toBe('string');
    expect(JSON.stringify(r)).not.toBe(start);
  }
});

describe.each(FORMATS)('$title', ({ ext, make }) => {
  it('открывается с теми же значениями, что и обычный Excel', async () => {
    const r = await open(await make(shop('Т1', 20)), ext);
    expect(values(r)).toEqual(sample);
    expect(r.losses).toEqual([]);
    const m = r.wb.meta.get(r.wb.order[0])!;
    expect(m.cells.get('1:5')?.style?.numFmt).toMatch(/dd.mm.yyyy/);
    for (const c of m.cells.values()) expect((c.style?.font as { bold?: boolean; strike?: boolean } | undefined) ?? {}).not.toMatchObject({ bold: true });
  });

  it('все операции дают тот же итог, что на обычном Excel; отмена и повтор точные', async () => {
    expect(await runAll(await make(shop('Т1', 20)), ext)).toEqual(outcomes);
  });

  it('окно программы: просмотр, команды, перенос между файлами, сверка, рецепт, восстановление, сохранение', async () => {
    const work = mkdtempSync(join(dir, 'f-'));
    const put = async (name: string, rows: Row[]) => {
      const p = join(work, `${name}.${ext}`);
      writeFileSync(p, await make(rows));
      return p;
    };
    const svc = new CoreService(join(work, 'Резервные копии'));
    const pa = await put('Т1', shop('Т1', 20, false));
    const original = readFileSync(pa);
    const a = await svc.open(pa);
    const b = await svc.open(await put('Т9', shop('Т9', 3, false)));
    const [sa, sb] = [a, b].map((d: DocInfo) => d.sheets[0].id);
    const cell = async (d: DocInfo, r: number, c: number) => (await svc.cellInfo(d.docId, d.sheets[0].id, r, c)).text;

    // Просмотр и строка состояния.
    const vp = await svc.viewport(a.docId, sa, { r1: 0, c1: 0, r2: 20, c2: 10 });
    expect(vp.cells.find(([r, c]) => r === 1 && c === 5)?.[2]).toBe('05.03.2026');
    expect(vp.cells.find(([r, c]) => r === 1 && c === 2)?.[2].replace(/\s/g, ' ')).toBe('1 012,50');
    expect(await svc.stats(a.docId, sa, [{ r1: 1, c1: 2, r2: 2, c2: 2 }])).toMatchObject({ sum: '2125', count: 2 });

    // Команда текстом: 5 штук каждого товара из файла Т1 в файл Т9, отмена и повтор сразу в двух файлах.
    const cmd = await svc.command(b.docId, { sheet: sb, text: 'Перекинь по 5 штук каждого товара с Т1 в Т9.' });
    expect(cmd.ok, JSON.stringify(cmd)).toBe(true);
    expect([await cell(a, 1, 3), await cell(b, 1, 3)]).toEqual(['15', '8']);
    await svc.exportKeyReport(null, join(work, 'отчёт.xlsx'));
    await svc.undo(b.docId);
    expect([await cell(a, 1, 3), await cell(b, 1, 3)]).toEqual(['20', '3']);
    await svc.redo(b.docId);
    await svc.undo(a.docId);

    // Сверка и перенос по ключу.
    const opts = { label: 'ключ', from: { docId: a.docId, sheet: sa }, to: { docId: b.docId, sheet: sb }, key: 'Артикул', columns: ['Остаток'], fill: 'all' as const, addMissing: false, move: false };
    expect(await svc.keyPreview({ ...opts, reportFilter: 'quantity' })).toMatchObject({ ok: true, preview: { count: 8, matched: 8 } });
    expect((await svc.keyTransfer(opts)).ok).toBe(true);
    expect(await cell(b, 1, 3)).toBe('20');

    // Строки между файлами и отбор в новый файл.
    expect((await svc.transfer({ from: { docId: a.docId, sheet: sa, kind: 'rows', rows: [1, 2] }, to: { docId: b.docId, sheet: sb, mode: 'insertRows', row: 1 }, label: 'строки', askOverwrite: false })).ok).toBe(true);
    expect([await cell(b, 1, 0), await cell(b, 2, 0), await cell(b, 3, 0), await cell(a, 1, 0)]).toEqual(['00101', '00102', '00101', '00103']);
    const picked = await svc.conditionToNewFile({ docId: a.docId, sheet: sa, conditions: [{ column: 'Цена', op: 'gt', value: 1500 }], join: 'and', label: 'отбор' });
    expect(picked.ok).toBe(true);

    // Простая команда и рецепт.
    expect((await svc.command(b.docId, { sheet: sb, text: 'поменяй местами Цена и Остаток' })).ok).toBe(true);
    expect([await cell(b, 0, 2), await cell(b, 0, 3)]).toEqual(['Остаток', 'Цена']);
    await svc.saveRecipe({ name: 'наоборот', steps: [{ op: 'reverseRows', params: {}, description: '' }] } as never);
    expect((await svc.runRecipe(b.docId, sb, 'наоборот')).ok).toBe(true);
    expect(await cell(b, 1, 0)).toBe('00108');

    // Аварийная копия и сохранение: исходник не тронут, .xlsx открывается с тем же содержимым.
    expect(await svc.checkpoint()).toBeGreaterThan(0);
    const all = (d: DocInfo) => svc.viewport(d.docId, d.sheets[0].id, { r1: 0, c1: 0, r2: 20, c2: 10 }).then((v) => v.cells.map(([r, c, text]) => [r, c, text]));
    const shownBefore = await all(b);
    if (ext !== 'xlsx') {
      expect(await svc.suggestSavePath(b.docId)).toMatch(/\.xlsx$/);
      await expect(svc.save(b.docId, b.path)).rejects.toThrow();
    }
    const saved = await svc.save(b.docId, join(work, 'Итог.xlsx'));
    expect(saved.dirty ?? false).toBe(false);
    await svc.close(b.docId);
    expect(await all(await svc.open(join(work, 'Итог.xlsx')))).toEqual(shownBefore);
    expect(readFileSync(pa).equals(original)).toBe(true);
  });
});

describe('Особенности форматов', () => {
  it('Excel из 1С: настоящие примечания и жирный шрифт остаются, выключенное начертание не включается', async () => {
    const zip = await JSZip.loadAsync(await xlsx1c(shop('Т1', 1)));
    const styles = await zip.file('xl/styles.xml')!.async('string');
    expect(styles).toContain('<b val="false"/>');
    zip.file('xl/styles.xml', styles.replace('<b val="false"/>', '<b val="true"/>'));
    const { wb } = await open(await zip.generateAsync({ type: 'uint8array' }), 'xlsx');
    const fonts = [...wb.meta.get(wb.order[0])!.cells.values()].map((c) => c.style?.font as Record<string, unknown> | undefined).filter(Boolean);
    for (const f of fonts) expect(f).not.toHaveProperty('strike', true);
    expect((await open(await writeXlsx(wb), 'xlsx')).wb.sheetNames()).toEqual(['Лист']);
  });

  it('расширение не совпадает с содержимым: решает содержимое', async () => {
    const rows = shop('Т1', 20);
    expect(values(await open(html(rows, 5), 'xls'))).toEqual(sample);
    expect(values(await open(await plainXlsx(rows), 'xls'))).toEqual(sample);
    expect(values(await open(await docx(rows), 'xlsx'))).toEqual(sample);
  });

  it('объединения: HTML, Word, табличный документ 8 и 7.7', async () => {
    const rows: Row[] = [['Звіт', null, null], ['а', 'б', 'в']];
    const area = [{ r1: 0, c1: 0, r2: 0, c2: 2 }];
    const merges = async (b: Uint8Array, ext: string) => { const { wb } = await open(b, ext); return wb.meta.get(wb.order[0])!.merges; };
    expect(await merges(mxl8(rows, [[0, 0, 2, 0]]), 'mxl')).toEqual(area);
    expect(await merges(mxl7(rows, 6, [[0, 0, 2, 0]]), 'mxl')).toEqual(area);
    expect(await merges(mxl7(rows, 7, [[0, 0, 2, 0]]), 'mxl')).toEqual(area);
    expect(await merges(Buffer.from('<table><tr><td colspan=3>Звіт<tr><td>а<td>б<td>в</table>'), 'htm')).toEqual(area);
  });

  it('табличный документ, записанный самой платформой 1С 8.3', async () => {
    const { wb } = await open(fixture('platform8.mxl'), 'mxl');
    const m = wb.meta.get(wb.order[0])!;
    expect(wb.size(wb.order[0])).toEqual({ rows: 42, cols: 21 });
    expect(wb.value(wb.order[0], 0, 0)).toMatch(/^Debit note/);
    expect(wb.value(wb.order[0], 6, 16)).toBe(-12.24);
    expect([m.merges.length, m.colWidths.size]).toEqual([2, 4]);
  });

  it.each(['chrome-ruled.pdf', 'chrome-plain.pdf'])('PDF на три страницы: %s — все 70 строк, переносы слов склеены', async (name) => {
    const { wb } = await open(fixture(name), 'pdf');
    const rows = wb.hf.getSheetValues(wb.order[0]).filter((r) => /^00\d{3}$/.test(String(r[0])));
    expect(rows.map((r) => r[0])).toEqual(Array.from({ length: 70 }, (_, i) => `00${101 + i}`));
    expect(rows[0].slice(1)).toEqual(['Товар №1 (41)', 1, 1012.5, 46086]);
    expect(rows[6][1]).toBe('Сукня жіноча довга з поясом і кишенями, розмір 42');
    expect(rows[8][2] ?? null).toBeNull();
  });

  it('понятные ошибки: пустой, обрезанный, чужой файл, PDF без текста', async () => {
    const rows = shop('Т1', 1);
    await expect(open(new Uint8Array(), 'xls')).rejects.toMatchObject({ code: 'emptyFile' });
    await expect(open(Buffer.from('просто текст'), 'mxl')).rejects.toMatchObject({ code: 'unsupportedFile' });
    await expect(open(pdf([[null]]), 'pdf')).rejects.toMatchObject({ code: 'pdfNoText' });
    await expect(open(Buffer.from('<html><body>нет таблицы</body></html>'), 'htm')).rejects.toMatchObject({ code: 'noTable' });
    const svc = new CoreService(join(dir, 'копии'));
    for (const { ext, make } of FORMATS.filter((f) => !['txt', 'htm'].includes(f.ext))) {
      const p = join(dir, `обрезан.${ext}`);
      writeFileSync(p, (await make(rows)).slice(0, 200));
      const e = await svc.open(p).then(() => null, (x: Error) => x);
      expect(e?.message, ext).toMatch(/[а-я]/);
    }
  });

  it('большие файлы: 20 000 строк с объединением в каждой читаются быстро', async () => {
    const rows = Array.from({ length: 20_000 }, (_, i): Row => [`00${i}`, 'Товар', null, i]);
    const merges = rows.map((_, i) => [1, i, 2, i] as [number, number, number, number]);
    const start = performance.now();
    for (const b of [mxl8(rows, merges), mxl7(rows, 6, merges)]) {
      const { wb } = await open(b, 'mxl');
      expect(wb.meta.get(wb.order[0])!.merges.length).toBe(20_000);
    }
    expect(performance.now() - start).toBeLessThan(15_000);
  });
});
