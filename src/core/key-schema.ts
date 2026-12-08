import { z } from 'zod';
import { zColumn } from './ops/common';

export const zColumnSpec = z.union([zColumn, z.object({ from: zColumn, to: zColumn })]);
export const zKeyColumns = z.union([zColumn, z.array(zColumn).min(1)]);
export type ColumnSpec = z.infer<typeof zColumnSpec>;
export type KeyColumns = z.infer<typeof zKeyColumns>;
