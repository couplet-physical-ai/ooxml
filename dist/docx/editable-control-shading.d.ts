import type { EditorCore } from './editor-core.js';
import type { ShadedRange } from './field-shading.js';
/**
 * The ranges Print Layout shades for `highlightEditableControls`: the content controls the
 * reader can type in, none when the option is off, the body cannot be edited, or Restrict Editing
 * allows only reading or comments (typing is then refused in the controls too). Computed once per
 * document, since the pages are drawn again on every scroll.
 */
export declare function editableControlShading(core: EditorCore): () => readonly ShadedRange[];
