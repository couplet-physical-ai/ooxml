import type { EditorCore } from './editor-core.js';
/**
 * A read-only surface still lets the reader focus the document, select text, move a caret with the
 * keyboard and copy. ProseMirror renders a non-editable document without a caret, so the browser's
 * own selection is followed and mirrored into the editor state: custom controls then see it through
 * `selection` and the formatting snapshot. Nothing here writes to the document. Returns a disposer.
 */
export declare function attachSurfaceNavigation(core: EditorCore): () => void;
