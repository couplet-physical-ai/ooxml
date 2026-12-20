/**
 * The deck's colour / font scheme as the data galleries (Table Styles, Chart
 * Colors, SmartArt, theme Variants) preview it: `ctx.theme` first, then the
 * handler's `themeColorMap`, then PowerPoint's default Office theme, so a tile
 * never renders with holes.
 *
 * @module render/ribbon-galleries/gallery-theme
 */
import type { PptxThemeColorScheme } from 'ooxml-core/pptx';
import type { RibbonGalleryContext } from './gallery-types.js';
/** PowerPoint's default "Office" theme colours (the 2023+ theme new decks get). */
export declare const OFFICE_THEME_COLORS: Readonly<PptxThemeColorScheme>;
export declare const THEME_COLOR_KEYS: ReadonlyArray<keyof PptxThemeColorScheme>;
/** The twelve scheme colours the selection's deck resolves to. */
export declare function galleryColorScheme(ctx: RibbonGalleryContext): PptxThemeColorScheme;
/** A stable gallery item id for a scheme name ("Blue II" -> "blue-ii"). */
export declare function schemeSlug(name: string): string;
/** Case-insensitive equality of two colour schemes over the twelve slots. */
export declare function colorSchemesEqual(a: Readonly<PptxThemeColorScheme> | undefined, b: Readonly<PptxThemeColorScheme> | undefined): boolean;
//# sourceMappingURL=gallery-theme.d.ts.map