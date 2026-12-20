/**
 * table-cells-format.ts: the Home tab's character formatting for a selected
 * table, decided once for every binding. With a cell range (or the table
 * frame) selected, Bold, Italic, Underline, Strikethrough, Text Shadow,
 * Character Spacing, Highlight, Change Case, a size, a font or a colour
 * applies to every run of every selected cell; the toggles read their state
 * from the first selected cell, as PowerPoint's ribbon shows it.
 *
 * Sizes are points here (cell units), the size the ribbon's box shows.
 *
 * @module render/table-cells-format
 */
import type { TablePptxElement } from 'ooxml-core/pptx';
import { type TableCellRef, type TableCellTextStyleUpdate } from 'ooxml-core/pptx/editor/render/table-cells-text-style';
import { type ChangeCaseMode } from './text-case-transform.js';
/** The character format the ribbon shows for selected table cells. */
export interface TableCellsTextFormat {
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strikethrough: boolean;
    /** Points, or `undefined` when neither the run nor the cell sets one. */
    fontSize: number | undefined;
    fontFamily: string | undefined;
    color: string | undefined;
    highlightColor: string | undefined;
    characterSpacing: number | undefined;
    textShadowColor: string | undefined;
}
/**
 * Character formatting update for selected table cells: extends core's
 * {@link TableCellTextStyleUpdate} with highlight, character spacing and text
 * shadow so every Home > Font control reaches table cells through one helper.
 */
export type TableCellsFontUpdate = TableCellTextStyleUpdate & {
    highlightColor?: string | undefined;
    characterSpacing?: number | undefined;
    textShadowColor?: string | undefined;
    textShadowBlur?: number | undefined;
    textShadowOffsetX?: number | undefined;
    textShadowOffsetY?: number | undefined;
};
/** Toggle update for table cell text shadow (matches shape text's shadow toggle). */
export declare function tableTextShadowUpdate(hasShadow: boolean): TableCellsFontUpdate;
/** The format of the first selected cell (its first run, else the cell style). */
export declare function tableCellsTextFormat(element: TablePptxElement, cells?: readonly TableCellRef[]): TableCellsTextFormat;
/**
 * The element patch that applies `update` to the selected cells (every cell
 * when `cells` is empty or omitted), or an empty patch when nothing changes.
 */
export declare function tableCellsTextStylePatch(element: TablePptxElement, cells: readonly TableCellRef[] | undefined, update: TableCellsFontUpdate): Partial<TablePptxElement>;
/**
 * Rewrite the character case of every run in the selected cells (every cell
 * when `cells` is empty or omitted), keeping `text`, `textRuns`, `textSegments`
 * and `rawXml` in sync. Returns an empty patch when nothing changed.
 */
export declare function tableCellsChangeCasePatch(element: TablePptxElement, cells: readonly TableCellRef[] | undefined, mode: ChangeCaseMode): Partial<TablePptxElement>;
//# sourceMappingURL=table-cells-format.d.ts.map