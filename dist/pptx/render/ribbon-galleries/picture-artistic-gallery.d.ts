import type { AdjustSection } from './picture-adjust-gallery.js';
/** True when a stored `artisticEffect` is gallery effect `name` (either spelling). */
export declare function isSameArtisticEffect(stored: string | undefined, name: string): boolean;
/** The effect names this gallery offers, in tile order (`none` first). */
export declare const PICTURE_ARTISTIC_EFFECT_NAMES: readonly string[];
export declare function pictureArtisticSections(): AdjustSection[];
export declare const PICTURE_ARTISTIC_EFFECTS_GALLERY: import("./gallery-module.js").RibbonGalleryModule;
//# sourceMappingURL=picture-artistic-gallery.d.ts.map