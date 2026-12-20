import type { FindReplaceSessionActions, FindReplaceSessionHost } from '../find-replace-session-actions.js';
import type { FindReplaceSession } from '../find-replace-session.js';
import type { PptxController } from './controller.js';
/** Find only (Ctrl+F), or Find and Replace (Ctrl+H). */
export type FindReplaceMode = 'find' | 'replace';
export interface FindReplaceControllerState {
    readonly open: boolean;
    readonly mode: FindReplaceMode;
    readonly session: FindReplaceSession;
}
export interface FindReplaceController extends PptxController<FindReplaceControllerState>, Omit<FindReplaceSessionActions, 'close'> {
    /** Open the bar in `mode` (searching the kept query again), or switch an open bar's mode. */
    open(mode?: FindReplaceMode): void;
    /** Close the bar: the matches go, the query, replacement and scopes stay. */
    close(): void;
    /**
     * Ctrl+F / Ctrl+H and the toolbar buttons: close the bar when it is open in `mode`, switch
     * an open bar to `mode`, or open it in `mode`.
     */
    toggle(mode?: FindReplaceMode): void;
    /** Open or close from a two-way bound flag (`v-model`, a host prop). */
    setOpen(open: boolean): void;
    /** Route an editor keymap action: `find` and `findReplace` toggle; returns whether it did. */
    handleShortcut(action: string | null | undefined): boolean;
}
export declare function createFindReplaceController(host: FindReplaceSessionHost): FindReplaceController;
//# sourceMappingURL=find-replace-controller.d.ts.map