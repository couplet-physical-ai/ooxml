import type { EditorCore } from './editor-core.js';
/** Restores the editor's mounted add-ins and keeps them in step with its preferences. */
export declare function watchWordAddIns(root: ShadowRoot, core: EditorCore): () => void;
