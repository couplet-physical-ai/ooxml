import type { InlineTextEditSnapshot } from './inline-list-types.js';
import type { InlineTextSelection } from './inline-selection-utils.js';
import type { ChangeCaseMode } from './text-case-transform.js';
/** Explicit model transaction. The caller ends the native editing session before applying it. */
export declare function transformInlineListCase(snapshot: InlineTextEditSnapshot, selection: InlineTextSelection | null, mode: ChangeCaseMode): InlineTextEditSnapshot;
//# sourceMappingURL=inline-list-case.d.ts.map