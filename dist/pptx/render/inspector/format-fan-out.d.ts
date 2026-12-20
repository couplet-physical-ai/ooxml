/**
 * Format pane edits: what one edit does to each selected element.
 *
 * A control that knows what the user changed builds its patch with
 * {@link formatEditPatch}: the shared planner evaluates the change against the
 * element's own values (an outline colour turns a line on where there is none,
 * a fill kind gets the defaults it needs, a font change reaches the runs) and
 * remembers the change behind the patch. {@link planFormatFanOut} then runs the
 * same planner over the rest of the selection, so the primary and the others
 * cannot drift. Every binding writes the result in one operation: one undo step.
 *
 * A patch no control described (an opaque one, or a copy of a described one) is
 * compared with the primary instead ({@link formatChangeFromPatch}). That is
 * conservative: only fields whose value the patch changed travel.
 *
 * What fans out: position, size, rotation, flips and opacity; shape style
 * (fill, outline, effects); text style including the runs; picture crop and
 * effects (pictures only); shape adjustments (same preset only); shape type
 * (shapes only); arrowheads (lines only). A picture replacement, relationship
 * id or media path never does. A locked element is skipped; the primary is
 * edited whatever its lock.
 *
 * @module render/inspector/format-fan-out
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { FormatChange } from './format-change.js';
/** One element's share of a multi-selection edit. */
export interface FormatFanOutEntry {
    readonly id: string;
    readonly patch: Partial<PptxElement>;
}
/** The patch `change` makes on `element`, described so the rest of a selection follows it. */
export declare function formatEditPatch(element: PptxElement, change: FormatChange): Partial<PptxElement>;
/**
 * The change an undescribed edit made to the primary element: what `patch` changed compared
 * with `primary`. Returns null when it changed nothing that fans out.
 */
export declare function formatChangeFromPatch(primary: PptxElement, patch: Partial<PptxElement>): FormatChange | null;
/**
 * Plan the edit that put `patch` on `primary` for the rest of `selection`: the change the patch
 * was described with, else what it changed. Locked elements and the primary are left out.
 */
export declare function planFormatFanOut(primary: PptxElement, patch: Partial<PptxElement>, selection: readonly PptxElement[]): FormatFanOutEntry[];
//# sourceMappingURL=format-fan-out.d.ts.map