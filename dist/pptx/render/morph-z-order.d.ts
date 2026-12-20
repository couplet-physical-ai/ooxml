/**
 * Stacking-order (z-index) journeys for stage-journeyed morph pairs.
 *
 * A stage-journeyed pair is painted directly on the live stage, in the
 * INCOMING slide's document order, so a pair whose stacking order swaps
 * between the two slides would pop to its new layer at frame 1 and never show
 * the outgoing slide's front relationship. The journeys computed here make
 * the browser step the swap while the shapes are mid-flight (PowerPoint
 * interpolates z-order continuously; a stepped swap synced to the motion is
 * the closest a discrete layer model gets). Pairs with ghosts are handled by
 * the overlay-order machinery instead (see `morph-overlay-order`).
 *
 * The journey values are REAL stage z-indices, never bare document indices:
 * the stage assigns `zIndexBase + index` to each top-level slide element (a
 * binding that paints master/layout shapes beneath the slide offsets the base
 * by their count), and a decomposed group's children stack inside the group's
 * own context by child index. A journey written in any other space lands the
 * pair behind (or above) every unrelated element for the whole morph.
 *
 * Everything here is pure.
 *
 * @module render/morph-z-order
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphPair } from './morph-types.js';
/** A z-index journey: the layer to start on and the element's own static layer. */
export interface ZOrderJourney {
    readonly from: number;
    readonly to: number;
}
/**
 * Stage-journeyed matched pairs whose stacking ORDER changes between the
 * slides, as incoming element id -> z-index journey.
 *
 * Within one stacking context, the journeyed elements share a fixed set of
 * layers (their incoming z-indices). Each starts on the layer its OUTGOING
 * rank would occupy among that set and ends on its own, so a pair that was in
 * front on the leaving slide begins the morph in front and steps behind
 * mid-flight, whatever else the stage stacks around it. Elements whose rank
 * does not change get no journey.
 *
 * @param pairs - Matched pairs from the morph matching pass.
 * @param flattenedFrom - The outgoing slide's elements in paint order (the
 *   flattened list the matcher worked on): decides who was in front.
 * @param toElements - The incoming slide's TOP-LEVEL elements, in document
 *   order: decides the real z-index each half rests on.
 * @param ghostIds - Outgoing ids the overlay paints; those pairs are skipped.
 * @param zIndexBase - The z-index the stage gives the first top-level element
 *   (a binding painting template shapes beneath the slide offsets by their count).
 */
export declare function computeZOrderSwaps(pairs: readonly MorphPair[], flattenedFrom: readonly PptxElement[], toElements: readonly PptxElement[], ghostIds?: ReadonlySet<string>, zIndexBase?: number): Map<string, ZOrderJourney>;
//# sourceMappingURL=morph-z-order.d.ts.map