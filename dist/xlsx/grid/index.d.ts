import { type GridClipboard } from '../clipboard.js';
import type { EditorContext, GridController } from 'ooxml-core/xlsx/ui';
export { editBridge, type EditBridge, type EditMode, type EditState } from 'ooxml-core/xlsx/ui';
/** The GridController plus the grid's status-bar mode. */
export interface GridControllerExt extends GridController {
    /** The grid's clipboard, which the Page Layout view reuses (events, marching ants). */
    clipboard: GridClipboard;
    /** Excel's mode indicator: 'ready' | 'enter' | 'edit' | 'point'. */
    mode(): string;
}
export declare function mountGrid(ctx: EditorContext, container: HTMLElement): () => void;
