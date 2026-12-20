import { type Block, type DocumentModel, type DocumentPropertyId, type GlossaryEntry } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { EditorLocale } from './localization.js';
import './locales/insert-parts-translations.js';
import type { QuickPartCommand } from './ribbon-action.js';
/**
 * Quick Parts > Document Property: a control bound to the property, showing its value (or, while
 * the property is empty, its name in brackets) and saved back to the document's property part.
 */
export declare function insertDocumentProperty(view: EditorView, model: DocumentModel, id: DocumentPropertyId, locale: EditorLocale): boolean;
/**
 * Inserts a glossary entry at the selection. A one-paragraph entry goes in as text at the cursor,
 * as Word inserts such a building block; a longer one goes in as paragraphs.
 */
export declare function insertGlossaryEntry(view: EditorView, model: DocumentModel, entry: GlossaryEntry): boolean;
/** The selected content as model blocks (for saving it to a gallery), or undefined when it is empty. */
export declare function selectionBlocks(view: EditorView, model: DocumentModel): Block[] | undefined;
/** Insert > Quick Parts: a document property or a gallery entry, at the selection. */
export declare function runQuickPart(view: EditorView, model: DocumentModel, command: QuickPartCommand, locale: EditorLocale, shared?: readonly GlossaryEntry[]): Promise<void>;
