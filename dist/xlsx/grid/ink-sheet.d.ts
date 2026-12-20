import type { InkBox, InkStroke } from 'ooxml-core/drawingml';
import { type InkObject } from 'ooxml-core/xlsx';
import type { GridView } from './grid-view.js';
export interface SheetInk {
    index: number;
    ink: InkObject;
    /** Its box on the sheet, in pixels at 100%. */
    box: InkBox;
}
/** Ink coordinates are kept at 100%; the grid's plane is drawn at the sheet's zoom. */
export declare const zoomOf: (view: GridView) => number;
/**
 * Every ink drawing of the shown sheet with its box at 100%. `editable` leaves out ink read only
 * in part (`InkObject.truncated`), whose strokes the tools must not change.
 */
export declare function sheetInks(view: GridView, editable?: boolean): SheetInk[];
/** The anchor of a box on the sheet (pixels at 100%). */
export declare function anchorOf(view: GridView, box: InkBox): import("ooxml-core/xlsx").DrawingAnchor;
/**
 * The drawing `entry` keeping only `strokes` (its own coordinates): its anchor fitted to them, as a
 * new stroke fits a growing one, so erasing its edge never leaves a frame larger than its ink.
 */
export declare function fittedInk(view: GridView, entry: SheetInk, strokes: InkStroke[]): {
    anchor: import("ooxml-core/xlsx").DrawingAnchor;
    ink: {
        strokes: InkStroke[];
        width: number;
        height: number;
    };
};
