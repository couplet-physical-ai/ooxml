import { type DocumentModel } from 'ooxml-core/docx';
/** Match Page Setup's measure range while preserving every other property exactly. */
export declare function withHeaderFooterDistance(model: DocumentModel, index: number, kind: 'header' | 'footer', inches: number): DocumentModel;
