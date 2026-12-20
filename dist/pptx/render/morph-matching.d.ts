/**
 * Element matching logic for morph transitions.
 *
 * Matches elements between two consecutive slides using a multi-pass
 * strategy: explicit `!!` naming convention, `a16:creationId` GUID identity,
 * the child correspondence that let two groups be decomposed, same-media
 * pictures, identical twins (same type / exact size / identical paint),
 * native shape-id matching (creationId-less decks only), and
 * type + proximity + size matching.
 *
 * @module render/morph-matching
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { MorphMatchResult, MorphPair } from './morph-types.js';
export { getElementMorphName } from './morph-name.js';
/**
 * The shape's `a16:creationId` GUID from its preserved raw XML
 * (`p:cNvPr/a:extLst/a:ext/a16:creationId/@id`), or `undefined`.
 *
 * This is the identity PowerPoint itself tracks across slides: duplicating a
 * slide copies each shape's creationId, so equal GUIDs mean "the same shape,
 * possibly moved/restyled" with none of the ambiguity of the numeric
 * `p:cNvPr/@id` (which is just a per-slide counter that independently
 * authored slides reuse for unrelated shapes).
 */
export declare function getElementCreationId(element: PptxElement): string | undefined;
/**
 * Match elements between two consecutive slides for morph transition.
 *
 * Matching passes (in priority order):
 *   1. Explicit !! naming convention (element name from cNvPr/@name, or text content)
 *   2a. `a16:creationId` GUID (PowerPoint's own cross-slide shape identity)
 *   2c. The child correspondence that let two groups be decomposed
 *   2d. Same media part (pictures: the same image)
 *   2e. Identical twins: same type, exact size, identical paint appearance
 *   2e2. Named text twins: same pane name, same box, same words
 *   2e3. Text twins: the same words, unique on both slides
 *   2f. Group twins: same-size groups whose child casts correspond one for one
 *   2b. Native shape id from `p:cNvPr/@id` (only when creationIds are absent)
 *   3. Type + proximity + size matching (same type within 300px, similar box)
 *
 * Matching is per level of the shape tree: two groups that pair are decomposed
 * so their contents can pair too, and a group with no counterpart stays one
 * object (see `morph-flatten`).
 *
 * Returns only matched pairs (no unmatched elements).
 *
 * @param fromSlide - The outgoing slide.
 * @param toSlide - The incoming slide.
 * @returns An array of matched element pairs.
 */
export declare function matchMorphElements(fromSlide: PptxSlide, toSlide: PptxSlide): MorphPair[];
/**
 * Full morph matching that also returns unmatched elements for fade in/out animations.
 *
 * @param fromSlide - The outgoing slide.
 * @param toSlide - The incoming slide.
 * @returns Matched pairs and unmatched elements on both sides.
 */
export declare function matchMorphElementsFull(fromSlide: PptxSlide, toSlide: PptxSlide): MorphMatchResult;
//# sourceMappingURL=morph-matching.d.ts.map