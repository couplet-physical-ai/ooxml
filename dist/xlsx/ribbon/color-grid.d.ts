/**
 * Excel's colour picker on the shared `office-ui-color-grid`: Automatic (or No Fill), Theme Colors
 * (ten columns, each a theme slot over five tints of the workbook theme), Standard Colors and More
 * Colors (the browser's colour input). The choice is a SpreadsheetML `Color` (`{ theme, tint }`
 * or `{ rgb }`), or undefined. This module is the thin adapter between that colour model and the
 * grid's swatches.
 */
import { type Color, type ThemePalette } from 'ooxml-core/xlsx';
import { type OfficeColorPick, type OfficeUiColorGrid } from '../../controls.js';
type Translate = (key: string, vars?: Record<string, string | number>) => string;
export interface ColorGridOptions {
    /** First row: 'Automatic' (font colour) or 'No Fill' (fill colour). */
    automaticLabel?: string;
    theme?: ThemePalette;
    t: Translate;
}
/** The CSS colour a `Color` shows in the workbook theme (for swatches and the split bar). */
export declare function cssColor(color: Color | undefined, theme?: ThemePalette): string;
/**
 * The shared colour grid showing a workbook theme, with every name translated. `noneLabel` is
 * the first row's command (Automatic, No Fill, No Color): choosing it picks no colour.
 */
export declare function excelColorGrid(doc: Document, theme: ThemePalette, t: Translate, options?: {
    noneLabel?: string;
    moreLabel?: string;
    label?: string;
}): OfficeUiColorGrid;
/**
 * The SpreadsheetML colour a pick stands for: a theme swatch keeps its slot and tint (so it
 * follows the workbook theme), anything else is its RGB. `alpha` writes `FFRRGGBB`.
 */
export declare function pickedExcelColor(pick: OfficeColorPick, alpha?: boolean): Color | undefined;
/** The grid's `value` for a colour: its resolved hex, or the none command. */
export declare function excelGridValue(color: Color | undefined, theme: ThemePalette): string;
export declare function openColorGrid(anchor: HTMLElement, choose: (color: Color | undefined) => void, options: ColorGridOptions): void;
export {};
