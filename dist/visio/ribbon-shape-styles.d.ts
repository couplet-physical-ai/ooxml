import { type VisioQuickStyleColor } from 'ooxml-core/visio';
import type { OfficeGalleryItem, OfficeGalleryState } from '../ribbon/gallery.js';
import type { CommandSpec } from './ribbon-parts.js';
export declare const QUICK_STYLES_HINT = "Theme styles from the drawing's theme. A drawing without a theme gets the fixed Office colours shown here.";
/** Stable gallery item id for a colour slot and style matrix. */
export declare const quickStyleItemId: (color: VisioQuickStyleColor, matrix: number) => string;
/** The gallery's items: one row per style matrix, one column per theme colour, as in Visio. */
export declare function quickStyleItems(): OfficeGalleryItem[];
export declare function quickStyleGalleryState(disabled: boolean): OfficeGalleryState;
/**
 * Home > Shape Styles > Quick Styles: the shared Office gallery, shown as Visio's row of tiles with
 * a More button, raising typed format actions.
 */
export declare function quickStyleGallery(doc: Document): HTMLElement;
export declare const bevelItemId: (id: string) => string;
export declare const rotationItemId: (id: string) => string;
/** Stable menu ids of the effect presets, shared with the selection state sync. */
export declare const glowItemId: (size: number, accent: number) => string;
export declare const softEdgesItemId: (size: number) => string;
export declare const reflectionItemId: (id: string) => string;
/** Home > Shape Styles > Effects: shadow, reflection, glow and soft edge presets. */
export declare function effectsOptions(): CommandSpec[];
