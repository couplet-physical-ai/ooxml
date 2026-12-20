/**
 * Pasting from Word: its clipboard HTML is normalised by the core reader before ProseMirror
 * parses it, so `mso-list` paragraphs paste as real lists (each pasted list gets a new
 * definition in the document's numbering), classes and headings as the document's own
 * paragraph styles, and Word-only run formatting as run properties. Other HTML passes through.
 */
import { WordPasteStyles, type DocumentModel, type InlineImage, type WordPasteMode } from 'ooxml-core/docx';
import { Plugin, PluginKey } from 'prosemirror-state';
import { PastedWordNotes } from './word-paste-notes.js';
/** Word's HTML in the editor's terms, registering its lists in `model`; `null` when not Word's. */
export declare function wordHtmlForPaste(html: string, model: DocumentModel, mode?: WordPasteMode, pictures?: readonly (InlineImage | undefined)[], styles?: WordPasteStyles, notes?: PastedWordNotes): string | null;
export declare const wordPasteKey: PluginKey<any>;
/** Normalises pasted Word HTML for the body editor; `mode` is read at each paste. */
export declare function wordPastePlugin(model: () => DocumentModel, mode?: () => WordPasteMode, pictures?: () => readonly (InlineImage | undefined)[] | undefined, allowDocumentParts?: boolean): Plugin;
