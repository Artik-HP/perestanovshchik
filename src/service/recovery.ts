import { mkdir, readFile, readdir, rm, stat } from 'node:fs/promises';
import { join } from 'node:path';
import { deserialize, serialize } from 'node:v8';
import { z } from 'zod';
import { Workbook, type SheetInput } from '../core/workbook';
import type { RecoveryItem } from './types';
import { writeAtomic } from './files';

const ID = /^[a-f0-9-]{36}$/i;
const manifestSchema = z.object({ name: z.string().min(1), path: z.string(), losses: z.array(z.string()).default([]) });
type Manifest = z.infer<typeof manifestSchema>;
type Named = ReturnType<Workbook['hf']['getAllNamedExpressionsSerialized']>[number];

interface Snapshot {
  version: 1;
  sheets: SheetInput[];
  names: (Omit<Named, 'scope'> & { sheet?: string })[];
}

/** Компактный снимок без промежуточной книги ExcelJS и без потери метаданных. */
export function captureWorkbook(wb: Workbook): Uint8Array {
  const snapshot: Snapshot = {
    version: 1,
    sheets: wb.order.map((id) => ({ name: wb.sheetName(id), cells: wb.hf.getSheetSerialized(id), meta: wb.meta.get(id) })),
    names: wb.hf.getAllNamedExpressionsSerialized().map(({ scope, ...rest }) => ({
      ...rest, sheet: scope === undefined ? undefined : wb.sheetName(scope),
    })),
  };
  return serialize(snapshot);
}

export function restoreWorkbook(data: Uint8Array): Workbook {
  const snapshot = deserialize(data) as Partial<Snapshot> | null;
  if (snapshot?.version !== 1 || !Array.isArray(snapshot.sheets) || !snapshot.sheets.length || !Array.isArray(snapshot.names)) {
    throw new Error('invalid workbook recovery format');
  }
  const wb = Workbook.create(snapshot.sheets);
  if (snapshot.names.length) {
    wb.hf.batch(() => {
      for (const { name, expression, sheet, options } of snapshot.names!) {
        wb.hf.addNamedExpression(name, expression, sheet === undefined ? undefined : wb.sheetId(sheet), options);
      }
    });
    wb.hf.clearUndoStack();
  }
  return wb;
}

export class RecoveryStore {
  constructor(private readonly dir: string) {}

  private file(id: string, extension: 'book' | 'json'): string {
    if (!ID.test(id)) throw new Error('invalid recovery id');
    return join(this.dir, `${id}.${extension}`);
  }

  async list(): Promise<RecoveryItem[]> {
    let names: string[];
    try {
      names = await readdir(this.dir);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') return [];
      throw error;
    }
    const found = await Promise.all(names.filter((name) => name.endsWith('.json') && ID.test(name.slice(0, -5))).map(async (name) => {
      try {
        const id = name.slice(0, -5);
        const meta = await this.metadata(id);
        const workbook = await stat(this.file(id, 'book'));
        return { id, name: meta.name, path: meta.path, time: workbook.mtime.toISOString() };
      } catch {
        // Одна неполная копия не мешает восстановить остальные.
        return null;
      }
    }));
    return found.filter((item): item is RecoveryItem => item !== null).sort((a, b) => b.time.localeCompare(a.time));
  }

  async put(id: string, meta: Manifest, data: Uint8Array): Promise<void> {
    await mkdir(this.dir, { recursive: true });
    await writeAtomic(this.file(id, 'json'), JSON.stringify(meta));
    await writeAtomic(this.file(id, 'book'), data);
  }

  private async metadata(id: string): Promise<Manifest> {
    return manifestSchema.parse(JSON.parse(await readFile(this.file(id, 'json'), 'utf8')));
  }

  async read(id: string): Promise<{ meta: Manifest; data: Uint8Array }> {
    return { meta: await this.metadata(id), data: await readFile(this.file(id, 'book')) };
  }

  async remove(id: string): Promise<void> {
    await rm(this.file(id, 'json'), { force: true });
    await rm(this.file(id, 'book'), { force: true });
  }
}
