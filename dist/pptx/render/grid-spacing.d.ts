/** The `cx`/`cy` shape of `PptxGridSpacing`. Only `cx` (horizontal spacing) is
 * used: PowerPoint's grid is square, and every binding's snap step is a
 * single number applied to both axes. */
export interface GridSpacingEmu {
    cx: number;
    cy?: number;
}
/**
 * Convert an authored grid spacing (EMU) to a CSS pixel step, rounding to the
 * nearest integer. Falls back to `fallbackPx` when `gridSpacing` is absent or
 * converts to a non-positive value.
 */
export declare function computeGridSpacingPx(gridSpacing: GridSpacingEmu | undefined, fallbackPx: number): number;
//# sourceMappingURL=grid-spacing.d.ts.map