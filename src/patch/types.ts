import type { Op } from '../plan/types.ts';

export interface AppliedOp {
  readonly index: number;
  readonly op: Op;
  readonly touched: readonly string[];
}
