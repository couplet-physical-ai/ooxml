import { type DocxSelectionRange } from 'ooxml-core/docx/ui';
import type { EditorCore } from './editor-core.js';
/** A selection in the body text, as document positions (`from` equals `to` for a caret). */
export interface DocxTextRange {
    from: number;
    to: number;
}
/** The body selection in automation positions, or null outside body paragraphs. */
export declare function selectionRangeOf(core: EditorCore): DocxSelectionRange | null;
export declare function textSelection(core: EditorCore): DocxTextRange | null;
/** Focuses the body text, with the selection at `range` clamped to the document when given. */
export declare function focusText(core: EditorCore, range?: DocxTextRange | null): void;
