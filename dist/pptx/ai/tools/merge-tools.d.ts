/**
 * The `merge_tables` tool executor: a deterministic, first-class table merge.
 * It reads two table elements from a slide, merges them via
 * {@link mergeTableElements}, and produces a single slides change that REMOVES
 * both originals and ADDS the merged table, routed through the write policy so
 * it stages (default) or applies as one undoable history entry.
 */
import type { AiToolExecutor } from './executor-base.js';
/** Table-merge executor keyed by tool name. */
export declare const mergeExecutors: {
    merge_tables: AiToolExecutor;
};
//# sourceMappingURL=merge-tools.d.ts.map