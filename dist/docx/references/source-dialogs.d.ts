import type { Bibliography, BibliographySource, BibliographyStyle, CitationOptions, WordReferences } from 'ooxml-core/docx/ui';
import type { ReferencesDialog } from './dialog.js';
export declare function manageSourcesDialog({ SOURCE_FIELDS, SOURCE_LIMIT, SOURCE_TYPES }: WordReferences, dialog: ReferencesDialog, data: Bibliography, save: (sources: BibliographySource[]) => void): void;
export declare function insertCitationDialog({ SOURCE_LIMIT }: WordReferences, dialog: ReferencesDialog, data: Bibliography, insert: (tag: string, options: CitationOptions, placeholder?: BibliographySource) => void): void;
export declare function styleDialog(dialog: ReferencesDialog, current: BibliographyStyle | undefined, apply: (style: BibliographyStyle) => void): void;
