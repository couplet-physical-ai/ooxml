import { type ComputedStyleReader } from '../render/foreign-object-style-inline.js';
/** The `visibility` a live stage element declares in its own `style`, carried by its clone. */
export declare const RASTER_VISIBILITY_ATTRIBUTE = "data-pdf-raster-visibility";
/**
 * Mark every element of `stage` that declares a `visibility` in its own `style` with
 * {@link RASTER_VISIBILITY_ATTRIBUTE}. Returns the function that takes the marks off again (call
 * it in a `finally` once the clone is taken).
 */
export declare function markDeclaredVisibility(stage: HTMLElement): () => void;
/**
 * The declarations a `shadow` picture of `target` gives it, `!important` each and escaped for a
 * double-quoted attribute: its computed style while the live stage is isolated for that capture
 * (so values derived from its now transparent `color` follow, as in a capture), prepared the way
 * the capture clone is.
 */
export declare function shadowTargetStyle(stage: HTMLElement, target: Element, readComputedStyle?: ComputedStyleReader): string;
//# sourceMappingURL=pdf-vector-raster-live.d.ts.map