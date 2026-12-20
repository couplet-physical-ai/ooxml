import type { Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { DocumentModel } from 'ooxml-core/docx';
import type { WordReferences } from 'ooxml-core/docx/ui';
import type { EditorCore } from '../editor-core.js';
import { type ReferencesCommand } from '../references-ribbon.js';
export declare function refreshReferences(references: WordReferences, tr: Transaction, model: DocumentModel, locale: EditorCore['locale']): void;
export declare function runReferences(references: WordReferences, core: EditorCore, view: EditorView, command: ReferencesCommand): void;
