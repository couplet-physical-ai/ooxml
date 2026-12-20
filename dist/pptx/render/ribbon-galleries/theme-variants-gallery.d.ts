/**
 * Design > Variants: the theme's variants.
 *
 * When the package carries real variants (`themeVariants/` parts, read at load into
 * `PptxData.themeVariants`) those are offered: a pick applies the variant's colours and fonts, its
 * effect scheme and its background style. Otherwise four colour variants are computed from the
 * theme's own colour scheme, and the gallery says so: the scheme as it is, with light and dark
 * inverted (a dark background), and with the six accents shifted by two and by four places. A
 * computed pick writes a colour scheme only (fonts and the theme name stay), through the same
 * path the Colors gallery uses.
 *
 * @module render/ribbon-galleries/theme-variants-gallery
 */
import type { PptxThemeColorScheme } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
import type { RibbonGalleryContext } from './gallery-types.js';
export interface ThemeVariant {
    id: 'original' | 'inverted' | 'shiftTwo' | 'shiftFour';
    labelKey: string;
    label: string;
    scheme: PptxThemeColorScheme;
}
/** The four computed variants of `base`, in gallery order. */
export declare function themeVariants(base: PptxThemeColorScheme): ThemeVariant[];
/**
 * The scheme the computed variants derive from. When the deck's colours are one of a built-in
 * theme's four variants, that theme's own scheme is the base, so the four tiles stay put after a
 * pick (whatever the theme is called); any other colours are their own base.
 */
export declare function variantBase(ctx: RibbonGalleryContext): PptxThemeColorScheme;
export declare const THEME_VARIANTS_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=theme-variants-gallery.d.ts.map