import { type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
export declare function activeChartEx(ctx: EditorContext): {
    drawing: import("ooxml-core/xlsx").UnsupportedDrawingObject;
    index: number;
} | undefined;
export declare function chartAreaCommand(): Command;
export declare function chartSeriesCommand(): Command;
