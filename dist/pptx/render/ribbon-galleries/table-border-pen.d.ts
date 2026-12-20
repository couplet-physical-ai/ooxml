/**
 * The Draw Borders pen of Table Design (Pen Style, Pen Weight and Pen Color): what Borders draws
 * with. A viewer keeps one pen for its life, as PowerPoint keeps one per window, and passes it to
 * the galleries as `RibbonGalleryContext.tablePen`.
 *
 * @module render/ribbon-galleries/table-border-pen
 */
import type { RibbonGalleryContext, TableBorderPen, TableBorderPenDash, TableBorderPenStore } from './gallery-types.js';
/** PowerPoint's starting pen: a solid 1 pt black line. */
export declare const DEFAULT_TABLE_BORDER_PEN: TableBorderPen;
/** Pen Style's entries, in PowerPoint's order, with their English names. */
export declare const TABLE_PEN_DASHES: ReadonlyArray<{
    dash: TableBorderPenDash;
    label: string;
}>;
/** Pen Weight's entries in points, as PowerPoint lists them. */
export declare const TABLE_PEN_WEIGHTS: readonly number[];
/** A viewer's pen, starting at `initial` (PowerPoint's solid 1 pt black line by default). */
export declare function createTableBorderPen(initial?: TableBorderPen): TableBorderPenStore;
/** The pen the galleries draw with: the viewer's, or the default when it passes none. */
export declare function tablePenOf(ctx: RibbonGalleryContext): TableBorderPen;
/** "1 1/2" as PowerPoint writes it: whole points and a vulgar fraction ("1½"). */
export declare function penWeightText(weight: number): string;
/** CSS px for a pen weight in points. */
export declare function penWidthPx(weight: number): number;
/** `stroke-dasharray` for a pen dash, in units of the line width (the tiles' previews). */
export declare function penDashArray(dash: TableBorderPenDash): string | undefined;
//# sourceMappingURL=table-border-pen.d.ts.map