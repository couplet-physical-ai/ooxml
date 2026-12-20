import type { InlineListSeed, InlineTextEditSnapshot } from './inline-list-types.js';
import type { InlineTextSelection } from './inline-selection-utils.js';
export type InlineListSelectionResult = {
    kind: 'supported';
    snapshot: InlineTextEditSnapshot;
    selection: InlineTextSelection | null;
    bodyRange?: {
        start: number;
        end: number;
    };
} | {
    kind: 'unsupported';
    reason: string;
};
/** Current DOM offsets, not cloned data-seg-idx attributes, identify the selected runs. */
export declare function readInlineListSelection(seed: InlineListSeed, root: HTMLElement, selection?: Selection | null): InlineListSelectionResult;
/** Read a native beforeinput target range before the DOM or caret moves. */
export declare function readInlineListRange(seed: InlineListSeed, root: HTMLElement, range: Pick<AbstractRange, 'startContainer' | 'startOffset' | 'endContainer' | 'endOffset'> | null): InlineListSelectionResult;
/** Restore the same authored characters after an explicit run-format split. */
export declare function restoreInlineListBodySelection(seed: InlineListSeed, root: HTMLElement, bodyRange: {
    start: number;
    end: number;
}): boolean;
//# sourceMappingURL=inline-list-selection.d.ts.map