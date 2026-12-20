import { type VisioLayoutStyle } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
import { ViewerDialog } from './viewer-dialog.js';
type Run = (action: () => Promise<void>, message: string) => void;
/**
 * Home > Arrange > Auto Align & Space and Design > Re-Layout Page with its Layout dialog. Both
 * act on the selection (two or more shapes) or the whole page and commit one move batch, so a
 * layout is a single undo step. Glued connectors follow through core glue recalculation.
 */
export declare class ViewerLayout {
    #private;
    private readonly root;
    private readonly controller;
    private readonly run;
    readonly options: ViewerDialog;
    constructor(root: ShadowRoot, controller: ViewerController, run: Run);
    autoAlign(): void;
    reLayout(style: VisioLayoutStyle, spacing?: number): void;
    showOptions(): void;
    render(state: ViewerState): void;
    /** Whether Position can open for Auto Align & Space. */
    available(state: ViewerState): boolean;
}
export {};
