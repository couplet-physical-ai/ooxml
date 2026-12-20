/**
 * Undoing the abutting-edge bleed (`abutting-edge-bleed.ts`) on rendered DOM.
 *
 * A grown box is only hidden by the cover that stands on top of it in the
 * stage. A morph transition overlay clones the outgoing stage and moves its
 * shapes apart, so a clone of the grown box would carry its 2 px growth into
 * the open. The renderer therefore records the authored value of every style
 * key the bleed patch overwrote, and {@link stripAbuttingEdgeBleeds} puts them
 * back on a clone before it is animated.
 */
import type { CssStyleMap } from '../../index.js';
/**
 * Remember, on `el`, the value each key of `patch` had in `before` (the style
 * the element was painted with ahead of the bleed). A no-op for an empty patch.
 */
export declare function markAbuttingEdgeBleed(el: HTMLElement, patch: CssStyleMap, before: Readonly<Record<string, unknown>>): void;
/** Restore the authored box and fill of every grown element under `root`. */
export declare function stripAbuttingEdgeBleeds(root: ParentNode): void;
//# sourceMappingURL=edge-bleed-restore.d.ts.map