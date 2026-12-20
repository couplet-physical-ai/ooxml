import { type SheetViewMode } from 'ooxml-core/xlsx';
import type { Command } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare const currentZoom: (ctx: EditorContext) => number;
export declare function setZoom(ctx: EditorContext, percent: number): void;
/** The zoom at which the selection fills the visible grid (10 to 400 percent). */
export declare function zoomToFit(ctx: EditorContext): number | undefined;
/** Switches the active sheet's view (`sheetView/@view`); Normal is no mode. */
export declare function setViewMode(ctx: EditorContext, mode: SheetViewMode | undefined): void;
export declare function viewCommands(): Command[];
