import type { EditorCore } from './editor-core.js';
/** Builds the Draw panel once, in the editor's language, and defines its pen strip. */
export declare function mountDrawPanel(core: EditorCore): void;
export { destroyDraw, handleDrawAction, resetDraw, syncDraw } from './draw-actions.js';
export { setDrawHelpers } from './draw-helpers.js';
