/**
 * Utilities for reading and restoring text selections within the inline text
 * editor contentEditable, and for applying style updates to a subset of text
 * segments based on the current selection. Framework-agnostic (uses DOM globals
 * only; no framework imports).
 */
import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
export { getInlineEditorSelection, getInlineEditorSelectionResult, } from './inline-editor-selection.js';
export type { InlineEditorSelectionResult } from './inline-editor-selection.js';
/** Describes which segments (and offsets within them) are selected. */
export interface InlineTextSelection {
    startSegIdx: number;
    startOffset: number;
    endSegIdx: number;
    endOffset: number;
}
export declare function setPendingSelectionRestore(sel: InlineTextSelection | null): void;
/** Read-once: clears the stored value after returning it. */
export declare function getPendingSelectionRestore(): InlineTextSelection | null;
/**
 * Apply `updates` only to the characters within the selection range. Segments
 * at the boundaries are split; segments outside the range are copied unchanged.
 * Paragraph-break segments (`\n`) are always passed through unchanged.
 * `inherited` is the text box style a run without its own Latin face uses.
 *
 * Returns the new segments array AND the selection coordinates mapped to the
 * new segment indices (for cursor restoration).
 */
export declare function applyStyleToSelectedSegments(segments: TextSegment[], selection: InlineTextSelection, updates: Partial<TextStyle>, inherited?: TextStyle): {
    newSegments: TextSegment[];
    newSelection: InlineTextSelection;
};
/**
 * Set the DOM selection inside the inline editor using segment-level
 * coordinates. Finds `[data-seg-idx]` spans and navigates to the correct
 * text-node offsets.
 */
export declare function restoreSegmentSelection(editor: HTMLElement, startSegIdx: number, startOffset: number, endSegIdx: number, endOffset: number): void;
//# sourceMappingURL=inline-selection-utils.d.ts.map