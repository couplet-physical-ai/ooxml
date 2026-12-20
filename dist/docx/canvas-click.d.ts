import type { EditorCore } from './editor-core.js';
/**
 * A press on the bare canvas (the gutter beside the pages, or around the Draft paper) lands on no
 * text, so the browser would focus the canvas and leave typing nowhere. Word puts the caret at the
 * nearest text instead; do the same in both surfaces.
 */
export declare function attachCanvasClick(core: EditorCore): void;
