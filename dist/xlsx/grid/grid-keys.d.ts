import type { NavigationKey } from 'ooxml-core/xlsx';
import type { CellEditor } from './cell-editor.js';
import type { GridSelection } from './grid-selection.js';
import type { GridView } from './grid-view.js';
export interface KeyHost {
    view: GridView;
    selection: GridSelection;
    editor: CellEditor;
    openCellMenu(): void;
    openValidationList(): boolean;
    clearMarquee(): boolean;
    prepareCopy(cut: boolean): void;
}
/** The navigation key for an arrow / Home / End / Page key event, or undefined. */
export declare function navigationKey(event: Pick<KeyboardEvent, 'key' | 'ctrlKey' | 'metaKey'>): NavigationKey | undefined;
/** Ready mode (not editing). */
export declare function readyKeyDown(host: KeyHost, event: KeyboardEvent): void;
/** Edit / Enter / Point mode keys of the in-cell editor. */
export declare function editorKeyDown(host: KeyHost, event: KeyboardEvent): void;
