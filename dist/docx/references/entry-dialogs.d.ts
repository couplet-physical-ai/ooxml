import type { CitationOptions, IndexOptions, WordReferences } from 'ooxml-core/docx/ui';
import type { ReferencesDialog } from './dialog.js';
type MarkOptions = {
    main: string;
    subentry: string;
    crossReference: string;
    bookmark: string;
    bold: boolean;
    italic: boolean;
};
export declare function markIndexDialog(dialog: ReferencesDialog, selection: string, bookmarks: string[], apply: (options: MarkOptions, all: boolean) => void): void;
export declare function insertIndexDialog({ INDEX_LEADERS, REFERENCE_LCID }: WordReferences, dialog: ReferencesDialog, locale: string, apply: (options: IndexOptions) => void): void;
export declare function markAuthorityDialog(references: WordReferences, dialog: ReferencesDialog, selection: string, apply: (long: string, short: string, category: number) => void): void;
export declare function authorityDialog(references: WordReferences, dialog: ReferencesDialog, apply: (category: number, passim: boolean, keep: boolean) => void): void;
export declare function citationOptions(dialog: ReferencesDialog, current?: CitationOptions): () => CitationOptions;
export {};
