/**
 * table-style-presets.ts - framework-agnostic table style preset catalogue.
 *
 * Pure data: the quick-style swatches (light / medium / dark families) shown in
 * every binding's table properties panel. Each preset carries the header fill /
 * foreground, banded-row background, and border colour applied when the user
 * picks it. Ported from the React viewer's `constants/table-styles.ts` so React,
 * Vue, and Angular consume one copy.
 *
 * `applyTableStylePreset` below is the assignment logic that decides which
 * cells get the header/band/border treatment from a chosen preset; it was
 * previously hand-ported into React, Vue, and Angular independently (Angular's
 * copy, in `table-properties-helpers.ts`, was the reference implementation).
 */
import type { PptxTableData, PptxTableRow } from 'ooxml-core/pptx';
/** A single table quick-style swatch. */
export interface TableStylePreset {
    id: string;
    label: string;
    /** Translation key for `label`; bindings paint the translated name. */
    labelKey: string;
    headerBg: string;
    headerFg: string;
    bandBg: string;
    borderColor: string;
}
export declare const TABLE_STYLE_PRESETS: TableStylePreset[];
/**
 * Apply a table quick-style preset to every cell's style. Header cells (the
 * first row, when `firstRowHeader` is set) get the header fill / foreground
 * + bold; banded body rows get the band background; every cell gets the
 * preset border colour. Returns a new rows array; does not mutate `td`.
 */
export declare function applyTableStylePreset(td: PptxTableData, preset: TableStylePreset): PptxTableRow[];
//# sourceMappingURL=table-style-presets.d.ts.map