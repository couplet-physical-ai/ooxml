import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function selectedDrawings(ctx: EditorContext): number[];
export declare function setDrawingSelection(ctx: EditorContext, indices: number[]): void;
export declare function selectDrawing(ctx: EditorContext, index: number, toggle: boolean): void;
/** The group child picked in the Selection Pane, while its group is the only selected drawing. */
export declare function selectedGroupChild(ctx: EditorContext): {
    drawing: number;
    path: number[];
} | undefined;
export declare function selectGroupChild(ctx: EditorContext, drawing: number, path: number[]): void;
