/**
 * Serialise a styled stage clone once as an {@link IsolatedTemplate}: every element gets a slot
 * at the end of its `style` attribute (where a picture writes its `visibility`), and each
 * subtree a picture may leave out is bracketed by marker comments. The markers and slots are
 * found again by a per-template nonce no slide text can contain, and none of them reach a
 * picture: each slot is replaced and each marker dropped, so a picture's markup is the clone
 * serialised as `XMLSerializer` writes it.
 *
 * A subtree may be left out of a picture that shows none of it only when leaving it out cannot
 * change anything else's pixels: it is out of flow (`position: absolute` or `fixed`, so it never
 * moves a sibling), its parent does not scroll (so no scrollbar depends on it), nothing in it
 * sets a CSS counter, and nothing outside it refers to an `id` inside it (a gradient, filter,
 * clip path or `<use>` target).
 */
import type { IsolatedTemplate } from './pdf-vector-raster-isolate.js';
/**
 * Build the template of `clone` (detached, styles inlined). `targetAttribute` marks the elements
 * to draw: the result maps each mark's value to the element's index. That mark and
 * {@link RASTER_VISIBILITY_ATTRIBUTE} are read and removed. The clone is changed (slots,
 * markers) and must not be reused.
 */
export declare function buildIsolatedTemplate(clone: Element, targetAttribute: string): {
    template: IsolatedTemplate;
    targets: Map<string, number>;
};
//# sourceMappingURL=pdf-vector-raster-template.d.ts.map