// Производительность: файл 100 000 строк × 50 столбцов открывается не дольше 10 с,
// перемещение столбца или строки — не дольше 2 с. Замер — на процессе ядра (CoreService).
import { existsSync, mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { CoreService } from '../src/service/service';
import type { DocInfo, ExecOptions } from '../src/service/types';

const ROWS = 100_000;
const COLS = 50;
const file = join(tmpdir(), `perest-perf-${ROWS}x${COLS}.xlsx`);
const svc = new CoreService(mkdtempSync(join(tmpdir(), 'perest-perf-bak-')));
let doc: DocInfo;
const times: Record<string, number> = {};

async function makeFile() {
  if (existsSync(file)) return;
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: file, useStyles: false, useSharedStrings: false });
  const ws = wb.addWorksheet('Данные');
  ws.addRow(Array.from({ length: COLS }, (_, c) => `Поле ${c + 1}`)).commit();
  for (let r = 2; r <= ROWS; r++) {
    const row: unknown[] = [];
    for (let c = 0; c < COLS - 1; c++) row.push(c % 3 === 0 ? `т${(r * 7 + c) % 1000}` : (r * 31 + c * 17) % 10_000);
    row.push({ formula: `B${r}+C${r}` }); // последний столбец — формулы
    ws.addRow(row).commit();
  }
  await wb.commit();
}

async function timed<T>(name: string, fn: () => Promise<T>): Promise<T> {
  const t0 = performance.now();
  const r = await fn();
  times[name] = Math.round(performance.now() - t0);
  return r;
}

const exec = (label: string, op: string, params: unknown): ExecOptions => ({
  label,
  calls: [{ op, params }],
  mergePolicy: 'expand',
  askOverwrite: false,
});

beforeAll(async () => {
  await makeFile();
}, 600_000);

afterAll(() => {
  // Последние замеры, мс — для отчёта.
  writeFileSync('tests-perf/last.json', JSON.stringify({ date: new Date().toISOString(), times }, null, 2));
});

describe('Производительность 100 000 × 50', () => {
  it('файл открывается не дольше 10 с', async () => {
    doc = await timed('open', () => svc.open(file));
    expect(doc.sheets[0].rows).toBe(ROWS);
    expect(doc.sheets[0].cols).toBe(COLS);
    expect(times.open).toBeLessThan(10_000);
  });

  it('первая видимая часть таблицы отдаётся быстро', async () => {
    await timed('viewport', () => svc.viewport(doc.docId, 0, { r1: 0, c1: 0, r2: 60, c2: 25 }));
    expect(times.viewport).toBeLessThan(500);
  });

  it('перемещение столбца — не дольше 2 с', async () => {
    const r = await timed('moveColumn', () =>
      svc.execute(doc.docId, exec('', 'moveColumns', { columns: ['#C'], target: { before: '#A' } })),
    );
    expect(r.ok).toBe(true);
    expect(times.moveColumn).toBeLessThan(2_000);
  });

  it('перемещение строки — не дольше 2 с', async () => {
    const r = await timed('moveRow', () =>
      svc.execute(doc.docId, exec('', 'moveRows', { rows: [50_000], target: { before: 2 } })),
    );
    expect(r.ok).toBe(true);
    expect(times.moveRow).toBeLessThan(2_000);
  });

  it('перемещение блока строк 1000 шт. в конец — не дольше 2 с', async () => {
    const r = await timed('moveRowsBlock', () =>
      svc.execute(doc.docId, exec('', 'moveRows', { rows: [{ from: 10, to: 1009 }], target: 'end' })),
    );
    expect(r.ok).toBe(true);
    expect(times.moveRowsBlock).toBeLessThan(2_000);
  });

  it('отмена перемещения — не дольше 2 с', async () => {
    await timed('undo', () => svc.undo(doc.docId));
    expect(times.undo).toBeLessThan(2_000);
  });
});
