/**
 * theme-gallery-presets: the exact theme set shown in the Design tab's Browse
 * Themes gallery, shared by every binding.
 *
 * This is a DIFFERENT set from core's `THEME_PRESETS`: it adds Wisp, Berlin,
 * Slice, and Dividend and omits Slate and Metropolitan, in this order:
 *
 *   office, facet, integral, ion, retrospect, organic,
 *   wisp, berlin, slice, dividend
 *
 * The six themes that also exist in core (office, facet, integral, ion,
 * organic, retrospect) are reused verbatim from core's `THEME_PRESETS` (looked
 * up by id) so their colour/font schemes stay canonical. The four gallery-only
 * themes are defined here as `PptxThemePreset` values with core's nested
 * `{ majorFont: { latin }, minorFont: { latin } }` font-scheme shape.
 */
import type { PptxTheme, PptxThemePreset } from 'ooxml-core/pptx';
/**
 * The gallery theme set, in canonical order. Six canonical core presets plus
 * the four gallery-only additions.
 */
export declare const GALLERY_THEME_PRESETS: readonly PptxThemePreset[];
/**
 * The gallery preset the deck's theme currently is, for highlighting the
 * active tile in Design > Browse Themes: the preset whose colour scheme the
 * theme carries, else the one whose name it carries, else undefined (a
 * custom or edited theme).
 */
export declare function activeGalleryThemePreset(theme: Pick<PptxTheme, 'name' | 'colorScheme'> | undefined): PptxThemePreset | undefined;
//# sourceMappingURL=theme-gallery-presets.d.ts.map