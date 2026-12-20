import type { SmartArtLayoutType } from 'ooxml-core/pptx';
/**
 * Practical node-count bounds per SmartArt layout category.
 *
 * These are soft, UX-level guards (not hard schema constraints): PowerPoint
 * itself will render most layouts with any number of top-level nodes, but
 * several layouts only make visual sense within a range. Surfacing the bounds
 * lets the properties panel disable add / remove and explain why, instead of
 * silently producing a broken-looking diagram.
 *
 * Bounds apply to the count of *top-level* nodes (items without a parentId),
 * which is what the add / remove affordances in the text pane operate on.
 *
 * This is the single shared implementation ported from what used to be three
 * near-identical per-binding copies (React, Vue, Angular). Each binding's own
 * `smartart-node-limits.ts` (or, for Angular, the node-bounds half of
 * `smart-art-node-style-helpers.ts`) is now a thin re-export of this module.
 *
 * @module smartart-node-limits
 */
/** A min/max bound for the number of top-level nodes in a layout. */
export interface SmartArtNodeBounds {
    /** Minimum sensible number of top-level nodes. */
    readonly min: number;
    /** Maximum sensible number of top-level nodes (undefined = unbounded). */
    readonly max?: number;
}
export declare const DEFAULT_BOUNDS: SmartArtNodeBounds;
/**
 * Resolve the node-count bounds for a given layout category.
 * Returns {@link DEFAULT_BOUNDS} when the layout has no specific table entry.
 */
export declare function getSmartArtNodeBounds(layout: SmartArtLayoutType | undefined): SmartArtNodeBounds;
/** Whether adding another top-level node stays within the layout's max. */
export declare function canAddTopLevelNode(layout: SmartArtLayoutType | undefined, topLevelCount: number): boolean;
/** Whether removing a top-level node keeps the count at or above the min. */
export declare function canRemoveTopLevelNode(layout: SmartArtLayoutType | undefined, topLevelCount: number): boolean;
/**
 * Build a short, human-readable explanation of the bounds for a layout, or
 * `undefined` when the layout imposes no meaningful limit (min <= 1, no max).
 * The returned string is intended as a tooltip / hint, not a hard error.
 *
 * This text is deliberately framework-neutral English (matching the
 * `pptx.smartArt.boundsHint*` i18n keys' English fallback text): a binding
 * that wants a translated string applies its own i18n lookup keyed off
 * {@link getSmartArtNodeBounds} on top of this, rather than this function
 * taking a translation dependency.
 */
export declare function describeSmartArtBounds(layout: SmartArtLayoutType | undefined): string | undefined;
//# sourceMappingURL=smartart-node-limits.d.ts.map