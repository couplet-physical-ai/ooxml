/**
 * Linked text box overflow utilities.
 *
 * Wraps the core `getLinkedTextBoxSegments` function and provides helpers for
 * computing which text segments should render in each box of a linked text box
 * chain. Framework-agnostic.
 */
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
/**
 * Options for the linked text box helpers.
 *
 * PowerPoint does NOT flow `a:linkedTxbx`: it is the DrawingML twin of Word's
 * `wps:linkedTxbx` and is not part of PresentationML's `a:bodyPr`. Measured with
 * COM `Slide.Export` on the linked-textbox fixture, PowerPoint keeps the whole
 * text in the head box (overflowing its border, unclipped) and leaves every
 * successor empty. The link is still parsed and round-trips, but the helpers
 * report "no chain" unless the caller passes `flow: true`.
 */
export interface LinkedTextBoxOptions {
    /** Opt in to flowing text along the chain. Default false (PowerPoint). */
    flow?: boolean;
}
/**
 * Determine whether an element participates in a linked text box chain that
 * the caller asked to flow (see {@link LinkedTextBoxOptions}).
 */
export declare function isLinkedTextBox(element: PptxElement, options?: LinkedTextBoxOptions): boolean;
/**
 * Determine whether an element is the head (seq 0) of a linked text box chain.
 */
export declare function isLinkedTextBoxHead(element: PptxElement, options?: LinkedTextBoxOptions): boolean;
/**
 * Compute the distributed text segments for a given element in a linked text
 * box chain.
 *
 * Returns the segments that this element should display after overflow
 * distribution, or `undefined` if the element is not part of a chain, is the
 * only member, or the caller has no sibling list to resolve the chain against.
 *
 * `slideElements` is nullable so every binding can call this unconditionally at
 * its text-render site: a surface that does not (yet) thread the sibling list
 * down, or renders an element outside any slide, degrades to the element's own
 * authored segments instead of forcing a guard into each view layer.
 *
 * `slideElements` is the slide's TOP-LEVEL list in every binding, including at
 * a group child's render site, so the chain lookup flattens it first. The
 * not-a-chain guard runs before the flatten because this is a per-element,
 * per-render call and all but a handful of elements exit here.
 */
export declare function getOverflowSegments(element: PptxElement, slideElements: readonly PptxElement[] | undefined, options?: LinkedTextBoxOptions): TextSegment[] | undefined;
/**
 * Build a complete segment distribution map for all linked text box chains on a
 * slide.
 *
 * Returns a map from element ID to the text segments that element should
 * render. Elements not in any chain are not included. Group children are
 * included: the map is keyed by element ID, which is unique slide-wide, so a
 * caller can look up a nested box without knowing where it sits.
 */
export declare function buildSlideOverflowMap(slideElements: readonly PptxElement[], options?: LinkedTextBoxOptions): Map<string, TextSegment[]>;
//# sourceMappingURL=linked-text-box-overflow.d.ts.map