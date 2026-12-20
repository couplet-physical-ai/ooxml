import { type RibbonInsertState } from '../render/ribbon-insert-state.js';
/** A single pointer gesture. The host owns the actual undoable insertion. */
export declare function createTextBoxDrawing(host: HTMLElement, read: () => RibbonInsertState): {
    start: () => void;
    cancel: () => void;
    sync(): void;
};
//# sourceMappingURL=text-box-drawing.d.ts.map