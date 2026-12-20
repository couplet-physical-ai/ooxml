import type { DocumentModel, HeaderFooterContent, Paragraph } from 'ooxml-core/docx';
export type HeaderFooterKind = 'headers' | 'footers';
export type PageNumberAlign = 'left' | 'center' | 'right';
export type PageNumberStyle = 'plain' | 'pageOfTotal';
export type HeaderFooterSlot = 'default' | 'first' | 'even';
/** A block id for new header/footer content, unique within this session and the document. */
export declare const newHeaderFooterId: () => string;
/** The first free `word/headerN.xml` / `word/footerN.xml` name among the parts the model uses. */
export declare function nextPartName(model: DocumentModel, kind: HeaderFooterKind): string;
/** A paragraph holding Word's PAGE field (`fldSimple`), showing 1 until Print Layout recalculates. */
export declare function pageNumberParagraph(id: string, align: PageNumberAlign, style?: PageNumberStyle): Paragraph;
export declare function enableSlot(model: DocumentModel, sectionIndex: number, slot: HeaderFooterSlot): DocumentModel;
export declare function withSlot(model: DocumentModel, kind: HeaderFooterKind, change: (existing: HeaderFooterContent | undefined) => HeaderFooterContent, sectionIndex: number, slot: HeaderFooterSlot, inherit?: boolean): DocumentModel;
/**
 * Insert > Page Number: puts a PAGE field at the given position of the selected section's header or
 * footer, creating that part when the document has none. An existing header or footer keeps its
 * content; its page-number paragraph is re-aligned, or one is added at the end.
 */
export declare function withPageNumber(model: DocumentModel, position: 'top' | 'bottom', align: PageNumberAlign, newId: () => string, sectionIndex?: number, style?: PageNumberStyle, slot?: HeaderFooterSlot): DocumentModel;
/** Insert > Header or Footer > Blank: creates an empty part when there is none; otherwise a no-op. */
export declare function withBlankHeaderFooter(model: DocumentModel, kind: HeaderFooterKind, newId: () => string, sectionIndex?: number, slot?: HeaderFooterSlot): DocumentModel;
