import { type GalleryKind } from './ribbon-gallery-look.js';
import type { RibbonAction } from './ribbon-action.js';
import type { RibbonIcon } from './ribbon-icons.js';
export { galleryLook } from './ribbon-gallery-look.js';
/** A command listed under a gallery's entries, such as Line Spacing Options. */
export interface GalleryCommand {
    label: string;
    action: RibbonAction;
}
/**
 * A dropdown command like `menuSelect`, but choosing opens a gallery of page thumbnails (Word's
 * Margins, Size, Orientation and Columns) instead of the browser's plain list. The real `<select>`
 * stays in the DOM so the editor keeps reading and writing `select.value`, and the keyboard still
 * changes it directly.
 */
export declare function menuGallery(label: string, icon: RibbonIcon, kind: GalleryKind, values: Array<[string, string]>, action: (value: string) => RibbonAction, options?: {
    compact?: boolean;
    momentary?: boolean;
    commands?: GalleryCommand[];
}): HTMLElement;
