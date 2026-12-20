import type { RibbonHomeItem } from './ribbon-home-spec.js';
/** Character Spacing presets; the value is the OOXML `spc` amount in 1/100 pt. */
export declare const HOME_CHARACTER_SPACING_ITEMS: readonly RibbonHomeItem[];
/** Change Case modes in PowerPoint's order; the value is the `ChangeCaseMode`. */
export declare const HOME_CHANGE_CASE_ITEMS: readonly RibbonHomeItem[];
/** Line spacing multipliers; the value is the multiplier as text (`1.15`). */
export declare const HOME_LINE_SPACING_ITEMS: readonly RibbonHomeItem[];
export declare const HOME_TEXT_DIRECTION_ITEMS: readonly RibbonHomeItem[];
export declare const HOME_COLUMN_ITEMS: readonly RibbonHomeItem[];
export declare const HOME_SELECT_ITEMS: readonly RibbonHomeItem[];
export { HOME_DRAWING_ARRANGE_ITEMS } from './ribbon-drawing-arrange.js';
/** Drawing > Shapes: the categorised gallery (the live state adds Recently Used Shapes). */
export declare const HOME_SHAPE_ITEMS: readonly RibbonHomeItem[];
/** Merge Shapes operations; keeps the `data-pptx-merge-op` automation hook. */
export declare const HOME_MERGE_ITEMS: readonly RibbonHomeItem[];
/**
 * Crop menu: aspect-ratio presets by group, then Fill and Fit. A preset's value
 * is `aspect:<w>:<h>`; Fill and Fit are `fill` and `fit`.
 */
export declare const HOME_CROP_ITEMS: readonly RibbonHomeItem[];
/** Decode a crop menu value. */
export declare function parseCropValue(value: string | number | undefined): {
    kind: 'aspect';
    width: number;
    height: number;
} | {
    kind: 'fill' | 'fit';
} | undefined;
/** Font size choices in points. */
export declare const HOME_FONT_SIZE_ITEMS: readonly RibbonHomeItem[];
/** Text highlight swatches. */
export declare const HOME_HIGHLIGHT_PRESETS: readonly string[];
//# sourceMappingURL=ribbon-home-menus.d.ts.map