import type { ViewerController, ViewerState } from './controller.js';
/**
 * Home > Tools > Text Block (Ctrl+Shift+4): the selected shape's text block gets a frame that
 * moves, eight resize handles and a rotation handle. Releasing writes one undoable format-text
 * edit with the TxtPinX/TxtPinY/TxtWidth/TxtHeight/TxtAngle cells.
 */
export declare class ViewerTextBlockTool {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        announce(message: string): void;
        edit(run: () => Promise<void>, success: string): void;
        /** The tool turned on or off. */
        changed(active: boolean): void;
    });
    get active(): boolean;
    toggle(): void;
    exit(): void;
    render(state: ViewerState): void;
    wire(): () => void;
}
