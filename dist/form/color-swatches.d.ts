import { type Translate } from 'ooxml-core/i18n';
/** One entry in the Office standard colour swatch grid. */
export interface OfficeColorSwatch {
    /** Swatch colour as a lower-case `#rrggbb` hex string. */
    hex: string;
    /** English fallback name for the swatch (used for tooltips/aria-labels). */
    label: string;
    /** Dictionary key of the name (`pptx.colorPicker.officeStandard.*`). */
    labelKey: string;
    /** Stable id from the name: `darkRed`, `lightGreen`. */
    id: string;
}
/** Office's ten Standard Colors, Dark Red to Purple, in their on-screen order. */
export declare const OFFICE_COLOR_SWATCHES: readonly OfficeColorSwatch[];
/**
 * The same catalogue flattened to bare `#rrggbb` hex strings, in the same
 * order as {@link OFFICE_COLOR_SWATCHES}. A drop-in replacement for the
 * `readonly string[]` swatch lists the vanilla and Svelte bindings each
 * hardcoded locally before this module existed.
 */
export declare const OFFICE_COLOR_SWATCH_HEXES: readonly string[];
/** A standard swatch's name in the viewer's locale (English without a translator or a key). */
export declare function officeColorSwatchLabel(swatch: OfficeColorSwatch, translate?: Translate): string;
