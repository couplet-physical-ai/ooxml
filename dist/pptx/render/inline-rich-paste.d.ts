/**
 * Paste into the inline text editor (`[data-inline-editor]` contenteditable), shared by every
 * binding. One listener on the viewer root:
 *
 * - clipboard HTML with formatting, bullets or alignment becomes runs (`html-text-paste.ts`),
 *   spliced into the body at the selection; the editor leaves (its blur commits the draft) and
 *   the body is written through the binding's element update (one Undo step); the editor then
 *   reopens with the caret after the pasted text;
 * - anything else, and every paste after Ctrl/Cmd+Shift+V (Keep Text Only), is inserted as plain
 *   text, never as raw markup.
 *
 * Table cell editors (`<input>`) and the notes and outline editors are not inline text editors
 * and are left alone.
 *
 * @module render/inline-rich-paste
 */
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import { type TextPasteFormat } from './html-text-paste.js';
/** The body after a rich paste, and where the caret goes. */
export interface InlineRichPasteResult {
    elementId: string;
    text: string;
    textSegments: TextSegment[];
    caret: number;
    format: TextPasteFormat;
}
/**
 * The rich paste of `html` into the editor `root` showing `element`, or `undefined` when the
 * clipboard has nothing a plain-text paste would lose (or the selection cannot be read).
 */
export declare function resolveInlineRichPaste(root: HTMLElement, element: PptxElement | null | undefined, html: string, format?: TextPasteFormat): InlineRichPasteResult | undefined;
/** What the viewer supplies. */
export interface InlineRichPasteOptions {
    /** The element whose inline text editor is open, or null. */
    getEditingElement(): PptxElement | null | undefined;
    /**
     * Make sure the editor is closed. The surface was just blurred, so the binding's blur
     * commit has already run; this must not commit again. Anything typed before the paste is
     * that commit's own undo step and the paste is the next one, so a binding that records
     * history when it renders (React) renders the blur commit here before the paste is written.
     */
    cancelEdit(): void;
    /** Write the patch through the editor's normal, history-tracked element update. */
    updateElement(elementId: string, patch: {
        text: string;
        textSegments: TextSegment[];
    }): void;
    /** Reopen the inline editor on the element. */
    enterEdit(elementId: string): void;
    /** Override the paste format (defaults to Keep Source Formatting). */
    getFormat?(): TextPasteFormat;
}
/**
 * Type `text` at the caret of the focused inline editor (a paste, a Tab). `insertText` keeps
 * native Undo and the editors' input pipeline; a Range is the fallback.
 */
export declare function insertInlineEditorText(doc: Document, text: string): void;
/** Attach once per viewer root; returns the detach function. */
export declare function attachInlineRichPaste(root: HTMLElement, options: InlineRichPasteOptions): () => void;
//# sourceMappingURL=inline-rich-paste.d.ts.map