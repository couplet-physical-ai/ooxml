import type { EditorCore } from './editor-core.js';
/** The existing grid engine with no application chrome, dialogs or file shortcuts. */
export declare function buildSurface(core: EditorCore): () => void;
