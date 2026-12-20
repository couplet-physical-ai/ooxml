/**
 * Design > Variants > Colors: PowerPoint's built-in colour schemes (the
 * installed `Document Themes 16/Theme Colors/*.xml`, generated into
 * `theme-color-schemes-data.ts`), headed by the deck's own scheme when it is
 * not one of them. A pick returns the whole twelve-slot scheme for the
 * binding to hand to `PptxHandler.updateThemeColorScheme`.
 *
 * @module render/ribbon-galleries/theme-colors-gallery
 */
import type { PptxThemeColorScheme } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
export interface ThemeColorSchemeEntry {
    name: string;
    colorScheme: PptxThemeColorScheme;
}
/** The built-in colour schemes, in gallery order. */
export declare function builtinThemeColorSchemes(): ThemeColorSchemeEntry[];
export declare const THEME_COLORS_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=theme-colors-gallery.d.ts.map