/**
 * The one text-style update every binding applies from the ribbon, the
 * inspector and the inline editor's keyboard shortcuts.
 *
 * With an inline selection the run-level half of `updates` is scoped to the
 * selected characters (`applyStyleToSelectedSegments`), an alignment or text
 * direction to the selected paragraphs, while the body-level half (`text-style-scope.ts`) still reaches `element.textStyle`; the
 * decoration flags the edit touched are then reconciled so the body's CSS
 * decoration agrees with the runs. Without a selection the whole update goes
 * to the body and to every run, the behaviour all five bindings already had.
 */
import type { PptxElement, TextSegment, TextStyle } from 'ooxml-core/pptx';
import type { InlineTextSelection } from './inline-selection-utils.js';
/** What a text-style update hands back to the binding. */
export interface TextStyleUpdateResult {
    /** The element patch to apply through the binding's update-element operation. */
    patch: Partial<PptxElement>;
    /** The selection remapped onto the new segments; `null` when there was none. */
    newSelection: InlineTextSelection | null;
}
/**
 * Build the element patch for `updates`.
 *
 * @param selection - The active inline text selection, or `null` for a
 *   whole-element edit.
 * @param segments - A fresher copy of the element's segments (a live inline
 *   edit whose text is not yet on the model); defaults to the element's own.
 */
export declare function applyTextStyleUpdate(element: PptxElement, updates: Partial<TextStyle>, selection: InlineTextSelection | null, segments?: readonly TextSegment[]): TextStyleUpdateResult;
//# sourceMappingURL=text-style-update.d.ts.map