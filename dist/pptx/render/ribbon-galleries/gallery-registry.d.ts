import type { RibbonGalleryApplyResult, RibbonGalleryContext, RibbonGalleryDescriptor, RibbonGalleryId } from './gallery-types.js';
/** Every gallery id, for tests and hosts. */
export declare const RIBBON_GALLERY_IDS: RibbonGalleryId[];
/** The descriptor a binding renders for gallery `id`. */
export declare function buildRibbonGallery(id: RibbonGalleryId, ctx: RibbonGalleryContext): RibbonGalleryDescriptor;
/**
 * What picking `itemId` in gallery `id` should do, or `null` when the pick
 * does not apply to the selection (the binding does nothing).
 */
export declare function applyRibbonGalleryItem(id: RibbonGalleryId, itemId: string, ctx: RibbonGalleryContext, action?: string): RibbonGalleryApplyResult | null;
//# sourceMappingURL=gallery-registry.d.ts.map