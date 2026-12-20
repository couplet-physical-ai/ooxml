import type { ThemeColorReference } from 'ooxml-core/docx';
import type { EditorState } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
/** Borders for the cells of a simple (structure-editable) table, edited per cell like Word's Borders menu. */
export type CellSide = 'top' | 'bottom' | 'left' | 'right';
export type TableBorderPreset = 'none' | 'bottom' | 'top' | 'left' | 'right' | 'all' | 'outside' | 'insideH' | 'insideV';
export interface BorderPen {
    style: string;
    sizeEighthPoints: number;
    color?: string;
    /** The Theme Colors reference of `color`, stored as `w:themeColor` with its tint or shade. */
    theme?: ThemeColorReference;
}
export interface TableBorderContext {
    tablePos: number;
    rows: number;
    columns: number;
    /** Inclusive cell rectangle covered by the selection. */
    rect: {
        top: number;
        bottom: number;
        left: number;
        right: number;
    };
    cells: Array<{
        pos: number;
        row: number;
        column: number;
        node: ProseMirrorNode;
    }>;
}
/** Word's default border pen: a single 0.5 pt automatic-colour line. */
export declare const DEFAULT_PEN: BorderPen;
/** The table and the cells the selection touches, or null outside a simple table. */
export declare function tableBorderContext(state: EditorState): TableBorderContext | null;
/**
 * Home > Borders for table cells. A side preset toggles: when every targeted edge already shows a
 * line they are removed, otherwise they are drawn with `pen`. `none` clears every edge of the
 * selection, inside and out.
 */
export declare function setCellBorders(view: EditorView, preset: TableBorderPreset, pen?: BorderPen): boolean;
/** Paint a single edge, including the neighbor's side of that edge. */
export declare function paintCellBorder(view: EditorView, tablePos: number, row: number, column: number, side: CellSide, pen: BorderPen | null): boolean;
export interface CellBorderSettings {
    scope: 'cell' | 'table';
    /** Edges to draw with `pen`; the others of the scope are cleared. */
    sides: Partial<Record<CellSide | 'insideH' | 'insideV', boolean>>;
    pen: BorderPen;
    /** Omitted preserves existing fill, null explicitly clears it. */
    fill?: string | null;
    /** The Theme Colors reference of a new `fill` (`w:themeFill`). */
    fillTheme?: ThemeColorReference;
}
/** Borders and Shading dialog, Cell or Table scope: draws the checked edges and clears the others. */
export declare function applyCellBorderSettings(view: EditorView, settings: CellBorderSettings): boolean;
/** What the dialog shows for `scope`: which edges have a line, and the first line's pen. */
export declare function readCellBorderSettings(state: EditorState, scope: 'cell' | 'table'): CellBorderSettings | null;
