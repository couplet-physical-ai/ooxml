import type { TextSegment } from 'ooxml-core/pptx';
import type { InlineTextEditSnapshot } from './inline-list-types.js';
import type { InlineTextSelection } from './inline-selection-utils.js';
export type InlineEditorSelectionResult = {
    kind: 'supported';
    selection: InlineTextSelection | null;
    snapshot?: InlineTextEditSnapshot;
} | {
    kind: 'unsupported';
    reason: string;
};
/** A rich editor's unsupported selection must not mean format the whole element. */
export declare function getInlineEditorSelectionResult(segments: TextSegment[] | undefined, options?: {
    preserveCaret?: boolean;
}): InlineEditorSelectionResult;
/**
 * Read the current browser selection and, if it falls within an
 * `[data-inline-editor]` element, return the segment-level range.
 *
 * Returns `null` when there is no editable text selected, the selection is
 * collapsed (just a cursor), or the selection is outside the inline editor.
 */
export declare function getInlineEditorSelection(segments: TextSegment[] | undefined): InlineTextSelection | null;
//# sourceMappingURL=inline-editor-selection.d.ts.map