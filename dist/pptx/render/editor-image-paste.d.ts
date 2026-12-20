import type { ImagePptxElement, TextPptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types.js';
/** A currently editable slide. Return null while loading or outside canvas editing. */
export interface EditorImagePasteTarget {
    documentId: object;
    slideId: string;
    canvasSize: CanvasSize;
}
export interface EditorImagePasteOptions {
    getCanvas(): HTMLElement | null;
    getTarget(): EditorImagePasteTarget | null;
    /** Use the normal editor command so selection, dirty state and Undo stay consistent. */
    insertElement(element: ImagePptxElement): void;
    /** A native HTML or text paste outside an inline editor creates a text box. */
    insertTextBox?(element: TextPptxElement): void;
}
/**
 * Handle native image paste for one focused canvas, without changing the
 * editor's internal element-clipboard keyboard priority. Bind once per viewer.
 * Dispose on document/load/slide transitions as well as unmount, including an
 * away-and-back navigation or a reload that reuses the same handler object.
 */
export declare function attachEditorImagePaste(root: HTMLElement, options: EditorImagePasteOptions): () => void;
//# sourceMappingURL=editor-image-paste.d.ts.map