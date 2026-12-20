import { type VisioPageTheme } from 'ooxml-core/visio';
import type { OfficeGalleryState, OfficeUiGallery } from '../ribbon/gallery.js';
export declare const THEMES_HINT = "Apply a theme to the current page. Quick-styled shapes take its colours; text keeps its own font.";
export declare const VARIANTS_HINT = "Pick one of the current theme's four colour variants.";
export declare const NO_THEME_VARIANTS = "Apply a theme to the page first.";
/**
 * Design > Variants > More > Embellishment: the levels, each writing the page's EmbellishmentIndex.
 * The decorative geometry is not drawn yet; see `ViewerThemes`.
 */
export declare const VARIANT_EMBELLISHMENTS: readonly [readonly ['low', 'Low'], readonly ['medium', 'Medium'], readonly ['high', 'High']];
/** The scheme submenus of Variants > More, in Visio's order. */
export declare const VARIANT_SCHEME_MENUS: readonly [readonly ['colors', 'theme-colors', 'Colors'], readonly ['fonts', 'theme-fonts', 'Fonts'], readonly ['effects', 'theme-effects', 'Effects'], readonly ['connectors', 'theme-connectors', 'Connectors']];
export type VariantScheme = (typeof VARIANT_SCHEME_MENUS)[number][0];
export declare const schemeItemId: (scheme: VariantScheme, id: string) => string;
export declare const themeItemId: (id: string) => string;
export declare const variantItemId: (index: number) => string;
/** Themes gallery: No Theme, then the built-in themes; the page's theme is marked applied. */
export declare function themesGalleryState(disabled: boolean, current: VisioPageTheme | undefined): OfficeGalleryState;
/** Variants gallery: the page theme's four variants, previewed by their first variant colours. */
export declare function variantsGalleryState(disabled: boolean, current: VisioPageTheme | undefined): OfficeGalleryState;
export declare const themesGallery: (doc: Document) => OfficeUiGallery;
export declare const variantsGallery: (doc: Document) => OfficeUiGallery;
/**
 * Variants > More: Colors, Fonts, Effects and Connectors list the built-in themes (the page's
 * current one is checked, see `ViewerThemes`); Embellishment lists its three levels.
 */
export declare function variantOptions(doc: Document): import("./ribbon-parts.js").RibbonCommand;
