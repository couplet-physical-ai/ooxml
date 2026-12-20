/**
 * The DOM contract and small view helpers every binding's gallery component
 * shares, so the five galleries are addressable the same way (the
 * framework-neutral e2e spec relies on these attributes).
 *
 * @module render/ribbon-galleries/gallery-view
 */
import type { RibbonGalleryDescriptor, RibbonGalleryItem } from './gallery-types.js';
/** On the gallery trigger (dropdown button, or an inline gallery's "more" button). */
export declare const RIBBON_GALLERY_ATTR = "data-ribbon-gallery";
/** On the dropped-down panel. */
export declare const RIBBON_GALLERY_POPUP_ATTR = "data-ribbon-gallery-popup";
/** On every tile button (inline strip and panel). */
export declare const RIBBON_GALLERY_ITEM_ATTR = "data-gallery-item";
/** On a contextual tab's button in the tab row. */
export declare const RIBBON_CONTEXTUAL_TAB_ATTR = "data-ribbon-contextual-tab";
/** How many tiles an inline gallery shows in the ribbon before "more". */
export declare const INLINE_GALLERY_TILE_COUNT = 6;
/** The tiles an inline gallery shows in the ribbon itself. */
export declare function inlineGalleryItems(descriptor: RibbonGalleryDescriptor, count?: number): RibbonGalleryItem[];
/** True when the descriptor has at least one tile. */
export declare function galleryHasItems(descriptor: RibbonGalleryDescriptor): boolean;
/**
 * A tile's accessible name: the translated key when the binding's dictionary
 * has it, the English fallback otherwise. `translate` returns the key itself
 * for a miss in every binding, which is what this checks for.
 */
export declare function galleryItemLabel(item: RibbonGalleryItem, translate: ItemTranslate): string;
/** A tile's tooltip, resolved like its name; the name when the tile has no tooltip of its own. */
export declare function galleryItemTitle(item: RibbonGalleryItem, translate: ItemTranslate): string;
type ItemTranslate = (key: string, params?: Readonly<Record<string, string | number>>) => string;
export declare function galleryTextLabel(translate: (key: string) => string, key: string | undefined, fallback: string): string;
export {};
//# sourceMappingURL=gallery-view.d.ts.map