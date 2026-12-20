import type { ViewerController, ViewerState } from './controller.js';
export type FindBar = HTMLElement & {
    open: boolean;
    value: string;
    status: string;
    statusTitle: string;
    replaceMode: boolean;
    replacement: string;
    replacementMaxlength: number;
    scope: string;
    scopeOptions: {
        value: string;
        label: string;
        disabled?: boolean;
    }[];
    matchCase: boolean;
    matchCaseDisabled: boolean;
    replaceDisabled: boolean;
    replaceAllDisabled: boolean;
    error: string;
    updateComplete: Promise<boolean>;
    show(): void;
    close(): void;
};
/**
 * Visio opens Find from Home > Editing rather than keeping a box in the ribbon. The shared
 * `office-ui-find-bar` sits under the ribbon, hidden until Find... or Ctrl+F; Enter and
 * Shift+Enter step through matching shapes and Escape clears, then closes.
 */
export declare function createFindBar(doc: Document): FindBar;
/** Route the find bar's queries and steps to the controller; `closed` restores focus. */
export declare function wireFindBar(bar: FindBar, controller: ViewerController, closed: () => void): () => void;
export declare function renderFindBar(bar: FindBar, state: ViewerState): void;
