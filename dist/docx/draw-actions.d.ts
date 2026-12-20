import type { EditorCore } from './editor-core.js';
import type { RibbonAction } from './ribbon-action.js';
type DrawAction = Extract<RibbonAction, {
    type: 'draw';
}>;
export declare function handleDrawAction(core: EditorCore, action: DrawAction): void;
/** Refreshes the Draw tab and the drawing surface (after every transaction and layout). */
export declare function syncDraw(core: EditorCore): void;
/** A new document: forget the strokes being joined, the lasso and a running replay. */
export declare function resetDraw(core: EditorCore): void;
export declare function destroyDraw(core: EditorCore): void;
export {};
