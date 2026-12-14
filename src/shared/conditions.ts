export const CONDITION_OPS = ['eq', 'ne', 'gt', 'lt', 'ge', 'le', 'contains', 'notContains', 'startsWith', 'endsWith', 'empty', 'notEmpty', 'between', 'inList', 'notInList', 'number', 'text', 'formula', 'error', 'duplicate', 'unique', 'sameColumn', 'differentColumn', 'mask', 'regex', 'period'] as const;
export type CondOp = (typeof CONDITION_OPS)[number];
