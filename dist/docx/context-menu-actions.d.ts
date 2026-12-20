import type { EditorView } from 'prosemirror-view';
/**
 * Cut or copy through the browser's own command so ProseMirror's clipboard serializer keeps rich
 * content; the async fallback keeps its HTML slice when that API is available.
 */
export declare function copyOrCut(view: EditorView, op: 'cut' | 'copy'): Promise<boolean>;
/** Whether the browser will let us read the clipboard; `true` when it cannot say. */
export declare function clipboardReadAllowed(): Promise<boolean>;
/** The clipboard's HTML and text (`null` for a type it does not hold). */
export interface ClipboardContents {
    html: string | null;
    text: string | null;
    rtf?: {
        html: string;
        text: string;
    };
}
/**
 * What the clipboard holds as HTML and as text, or `null` when the browser has no clipboard
 * API. Throws when it refuses to read (a denied permission).
 */
export declare function readClipboardContents(): Promise<ClipboardContents | null>;
/**
 * Uses ProseMirror's HTML parser for formatted content, with a plain-text API fallback. What was
 * read is recorded, so Paste Options can paste it again another way.
 */
export declare function pasteClipboard(view: EditorView, plainText?: boolean): Promise<boolean>;
