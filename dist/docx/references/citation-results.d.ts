import type { Transaction } from 'prosemirror-state';
import type { DocumentModel } from 'ooxml-core/docx';
import { type Bibliography, type WordReferences } from 'ooxml-core/docx/ui';
export declare function refreshCitationResults(references: WordReferences, tr: Transaction, model: DocumentModel, bibliography: Bibliography): void;
