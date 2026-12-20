import type { Command } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { COLOR_SCALES, DATA_BAR_COLORS, ICON_SETS } from 'ooxml-core/xlsx/ui';
/** Quick rule kinds opened by the Highlight Cells and Top / Bottom menus. */
export declare const QUICK_RULES: ReadonlyArray<readonly [kind: string, label: string]>;
export declare function styleCommands(): Command[];
export declare const tableStyleGalleryItems: (ctx: EditorContext) => {
    id: string;
    label: string;
    preview: string;
}[];
export declare const cellStyleGalleryItems: (ctx: EditorContext) => {
    id: string;
    preview?: string;
    label: string;
}[];
export { COLOR_SCALES, DATA_BAR_COLORS, ICON_SETS };
