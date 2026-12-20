/**
 * Where a slide's PARAGRAPHS go across a morph, and the two matching rules
 * that follow from it.
 *
 * Measured on PowerPoint 16's own render (`CreateVideo`) of issue #141's deck,
 * slides 17 to 18, and on decks built to isolate the rule:
 *
 *   - A text box whose paragraphs are redistributed over SEVERAL boxes on the
 *     other slide is not carried across. The deck's left column keeps its
 *     heading and first paragraph, but one of its paragraphs moves into the
 *     right column's box; both columns fade where they stand, although one of
 *     them keeps its `a16:creationId` and the other its `p:cNvPr` id and name.
 *     Pasting the same boxes so that every paragraph stays in one box makes
 *     PowerPoint glide them, and flattening the formatting changes nothing, so
 *     the split is what decides.
 *   - A text box that says exactly the same thing on both slides is carried
 *     across even when every id and its name differ: the deck's third column
 *     ("Object 3", parked off the left edge) glides in as "Object 6".
 *
 * Only paragraphs that are DISTINCTIVE on their slide count as evidence: a
 * heading repeated in two boxes on one slide ("Lor ipsumi" heads both columns)
 * says nothing about which box it belongs to.
 *
 * @module render/morph-text-flow
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphPair } from './morph-types.js';
/** Paragraph ownership on both slides, computed once per match. */
export interface MorphTextFlow {
    readonly from: ReadonlyMap<string, PptxElement>;
    readonly to: ReadonlyMap<string, PptxElement>;
}
export declare function morphTextFlow(fromElements: readonly PptxElement[], toElements: readonly PptxElement[]): MorphTextFlow;
/**
 * Whether pairing `fromEl` with `toEl` would contradict where their paragraphs
 * go: one of `fromEl`'s distinctive paragraphs lands in a DIFFERENT box on the
 * other slide, or one of `toEl`'s comes from a different box. PowerPoint does
 * not carry such a box across, whatever identity the two share.
 */
export declare function splitsTextFlow(flow: MorphTextFlow, fromEl: PptxElement, toEl: PptxElement): boolean;
/**
 * Pass: pair text boxes that say EXACTLY the same thing, when that text is
 * unique on both slides, however far apart they sit and whatever their ids
 * and names. A text box declares no paint and usually no shared name, so no
 * other identity pass can take it, and proximity stops at 300px.
 */
export declare function matchTextTwins(fromElements: readonly PptxElement[], toElements: readonly PptxElement[], usedFrom: Set<string>, usedTo: Set<string>): MorphPair[];
//# sourceMappingURL=morph-text-flow.d.ts.map