import type { Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { type DocumentModel, type TextRun } from 'ooxml-core/docx';
import { type Bibliography, type IndexLeader, type ReferenceTable, type WordReferences } from 'ooxml-core/docx/ui';
import type { EditorLocale } from '../localization.js';
export declare function dispatchReference(view: EditorView, tr: Transaction): void;
export declare function inlineReference(tr: Transaction, from: number, to: number, runs: TextRun[]): void;
export declare function markEntry(references: WordReferences, view: EditorView, code: string, all: string | undefined, format?: Pick<TextRun, 'bold' | 'italic' | 'underline'>): void;
export declare function bibliographyOf(references: WordReferences, model: DocumentModel): Bibliography | undefined;
export declare function setBibliography(references: WordReferences, tr: Transaction, model: DocumentModel, data: Bibliography): DocumentModel;
/** Rebuild each result on demand using the same paginated model as the table of contents. */
export declare function changeReferenceTables(references: WordReferences, tr: Transaction, model: DocumentModel, options: {
    kind: ReferenceTable;
    instruction?: string;
    leader?: IndexLeader;
    columns?: number;
    bibliography?: Bibliography;
    heading?: string;
    empty: string;
    locale: EditorLocale;
}): boolean;
export declare function selectedCitation(references: WordReferences, view: EditorView): {
    from: number;
    to: number;
    instruction: string;
    format: TextRun | undefined;
} | undefined;
export declare function selectedRunFormat(view: EditorView): Pick<TextRun, 'bold' | 'italic' | 'underline'>;
