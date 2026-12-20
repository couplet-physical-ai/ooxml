import { type ChartType } from 'ooxml-core/xlsx';
import type { Command } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** The chart types of Insert Chart (shared with other products) with the ribbon glyph of each. */
export declare const CHART_TYPES: ReadonlyArray<readonly [type: ChartType, label: string, glyph: string]>;
/** Picks an image file with a native file input. Resolves undefined when cancelled. */
export declare function pickImage(ctx: EditorContext, accept?: string): Promise<File | undefined>;
/** Inserts a picture file at the active cell (scaled to at most 640 px wide, like Excel's fit). */
export declare function insertPicture(ctx: EditorContext, file: File, t?: import("ooxml-core/xlsx/ui").Target | undefined): Promise<void>;
export declare const LOCAL_PICTURE = "This picture is only on this device. Collaborators see pictures in PNG, JPEG or GIF up to 4 MB.";
export declare function selectedSvg(ctx: EditorContext): {
    current: import("ooxml-core/xlsx/ui").Target;
    drawing: import("ooxml-core/xlsx").ImageObject;
    index: number;
} | undefined;
export declare function insertCommands(): Command[];
