/**
 * Design > Themes: the inline Themes gallery. Tiles are the built-in themes the Browse Themes menu
 * already offers (`GALLERY_THEME_PRESETS`), drawn as a small slide in the theme's own colours and
 * heading font; a pick returns the whole theme (colour and font scheme) for the binding's
 * "apply theme" path, the same one the Browse Themes menu runs.
 *
 * @module render/ribbon-galleries/themes-gallery
 */
import type { PptxThemeColorScheme } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
/** A slide in miniature: background, "Aa" in the heading font and the six accents. */
export declare function themeTileSvg(scheme: PptxThemeColorScheme, headingFont: string | undefined, size?: {
    width: number;
    height: number;
}): string;
export declare const THEMES_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=themes-gallery.d.ts.map