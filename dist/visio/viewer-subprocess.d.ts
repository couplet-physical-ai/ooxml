import type { ViewerController, ViewerState } from './controller.js';
import { InsertDialog } from './viewer-insert-dialog.js';
type Run = (action: () => Promise<void>, success: string) => void;
type Mode = 'new' | 'selection' | 'existing';
/**
 * Process > Subprocess. Create New and Create from Selection are one core transaction (one undo
 * step); Link to Existing adds a hyperlink to a chosen page. Links follow with Ctrl+click.
 */
export declare class ViewerSubprocess {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    private readonly run;
    readonly link: InsertDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, run: Run);
    reason(state: ViewerState, mode: Mode): string;
    start(mode: Mode): void;
    close(): void;
    render(state: ViewerState): void;
}
export {};
