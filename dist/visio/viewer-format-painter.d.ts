import type { ViewerController, ViewerState } from './controller.js';
export type FormatPainterMode = 'once' | 'sticky' | 'cancel';
/**
 * Visio's Format Painter: a click copies the selected shape's formatting and applies it once to
 * the next selection; a double click keeps it on until Escape or another click on the button.
 * Each application is one atomic, undoable edit of existing core format commands.
 */
export declare class ViewerFormatPainter {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, edit: (run: () => Promise<void>, success: string) => void);
    get armed(): boolean;
    /** Double clicking the button keeps the painter on (the second click arrives first). */
    wire(): () => void;
    run(mode: FormatPainterMode): void;
    render(state: ViewerState): void;
}
