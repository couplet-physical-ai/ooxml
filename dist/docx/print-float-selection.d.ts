import type { EditorView } from 'prosemirror-view';
export { locateFloat, selectedFloat } from './print-float-locate.js';
export interface PrintFloatHost {
    /** The `.dve-print-pages` element. */
    pages: HTMLElement;
    /** The editing surface whose keys a selected float takes over. */
    paper: HTMLElement;
    view(): EditorView | undefined;
    printActive(): boolean;
}
export interface PrintFloats {
    /** Redraws the selection frame; call after transactions and layouts. */
    refresh(): void;
    destroy(): void;
}
/**
 * Floating pictures, shapes and text boxes on Print Layout pages are selectable like in Word: a press selects the object
 * (the same node selection the Draft surface uses) and draws a frame with eight handles; dragging
 * moves it, corner handles resize it (keeping the aspect ratio for pictures; a second press on a shape
 * that holds text, or a double-click on any shape, edits its text in place), arrow keys nudge it and Delete
 * removes it. Each gesture is one transaction, so it is one undo step. Pictures behind the text
 * are only taken where no text is, so a press on text still places the caret.
 */
export declare function attachPrintFloatSelection(host: PrintFloatHost): PrintFloats;
