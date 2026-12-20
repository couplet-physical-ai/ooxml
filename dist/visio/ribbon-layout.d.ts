import type { OfficeGalleryState, OfficeUiGallery } from '../ribbon/gallery.js';
export declare function reLayoutState(reason: string | undefined): OfficeGalleryState;
/**
 * Design > Layout > Re-Layout Page: a shared `office-ui-gallery` of the automatic layouts. A pick
 * raises `{ type: 're-layout', style }`; the viewer keeps availability in step with the drawing.
 */
export declare function reLayoutGallery(doc: Document): OfficeUiGallery;
/** Design > Layout with Visio's dialog launcher (the Layout dialog; synced by ViewerLayout). */
export declare function layoutGroup(doc: Document, children: readonly HTMLElement[]): HTMLElement;
/** Enable the gallery, or disable it with the reason as its tooltip. */
export declare function syncReLayout(gallery: OfficeUiGallery, reason: string | undefined): void;
