/**
 * The contract every gallery module implements, plus the placeholder a
 * gallery uses before its catalogue lands.
 *
 * @module render/ribbon-galleries/gallery-module
 */
import type { RibbonGalleryApplyResult, RibbonGalleryContext, RibbonGalleryDescriptor, RibbonGalleryId } from './gallery-types.js';
export interface RibbonGalleryModule {
    build(ctx: RibbonGalleryContext): RibbonGalleryDescriptor;
    /**
     * `action` is the context menu entry chosen on the tile, when one was, or the `#rrggbb` a footer
     * command that asks for a colour (More Colors, Eyedropper) brought.
     */
    apply(itemId: string, ctx: RibbonGalleryContext, action?: string): RibbonGalleryApplyResult | null;
}
/** A gallery with no entries (disabled trigger). */
export declare function emptyGalleryModule(id: RibbonGalleryId, labelKey: string, label: string): RibbonGalleryModule;
//# sourceMappingURL=gallery-module.d.ts.map