/**
 * Pure helpers that turn the live canvas selection into AI "focused targets"
 * (the slides / elements the assistant should scope its work to) and into the
 * short chip labels shown in the AI panel.
 *
 * Shared by each binding's AI bridge (so `getFocusedTargets` reflects live
 * selection) and by the panel's focus chips / canvas highlight overlay, so all
 * five agree on what "the current focus" is and on the two-table merge
 * shortcut.
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { PptxAiFocusedTarget } from './bridge.js';
/** The selection inputs the focus derivation reads. */
export interface FocusSelectionInput {
    activeSlideIndex: number;
    selectedElementIds: readonly string[];
    selectedElementId: string | null;
}
/** One element ring to draw on the canvas: an explicit pick or a live-tool focus. */
export interface AiCanvasHighlight {
    slideIndex: number;
    elementId: string;
    /** `pick` = persistent user pick; `active` = transient AI-is-working ring. */
    variant: 'pick' | 'active';
}
/**
 * Derive focused targets from the live selection: one `element` target per
 * selected element on the active slide, or a single whole-`slide` target when
 * nothing is selected. Order and multiplicity are preserved (multi-select and
 * tables included) so callers can detect e.g. "exactly two tables".
 */
export declare function computeFocusTargets(input: FocusSelectionInput): PptxAiFocusedTarget[];
/** A renderable focus chip. `title` carries the full element id for hover. */
export interface FocusChip {
    key: string;
    label: string;
    title: string;
}
/**
 * Build display chips for the given targets. Slide targets read `Slide N`;
 * element targets read `<Type> <n>` (a friendly short label, full id on hover),
 * or `<Type> (missing)` when the element is no longer on the slide.
 */
export declare function focusTargetChips(targets: readonly PptxAiFocusedTarget[], slides: readonly PptxSlide[]): FocusChip[];
/** Whether the focus is exactly two table elements (drives the merge action). */
export declare function isTwoTableFocus(targets: readonly PptxAiFocusedTarget[], slides: readonly PptxSlide[]): false | {
    slideIndex: number;
    elementIdA: string;
    elementIdB: string;
};
/** Build the directive that fires `merge_tables` without a confirmation round-trip. */
export declare function mergeTablesDirective(slideIndex: number, elementIdA: string, elementIdB: string): string;
//# sourceMappingURL=focus-targets.d.ts.map