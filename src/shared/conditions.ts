export const CONDITION_OPS = ['eq', 'ne', 'gt', 'lt', 'ge', 'le', 'contains', 'notContains', 'startsWith', 'endsWith', 'empty', 'notEmpty'] as const;
export type CondOp = (typeof CONDITION_OPS)[number];
