import { type DocumentModel, type HeaderFooterDesign } from 'ooxml-core/docx';
import type { HeaderFooterKind, HeaderFooterSlot, enableSlot, newHeaderFooterId, nextPartName, withSlot } from './header-footer-commands.js';
import type { currentSectionIndex, sectionsOf } from './section-commands.js';
/** The helpers of the eager header and footer commands, passed in so they stay in one bundle. */
export interface HeaderFooterTools {
    enableSlot: typeof enableSlot;
    newHeaderFooterId: typeof newHeaderFooterId;
    nextPartName: typeof nextPartName;
    withSlot: typeof withSlot;
    sectionsOf: typeof sectionsOf;
    currentSectionIndex: typeof currentSectionIndex;
}
/**
 * Insert > Header or Footer > a design: puts the design's paragraphs in the selected section's
 * header or footer, creating the part when the document has none. Designs replace the story's
 * content, as picking a gallery design does in Word.
 */
export declare function withHeaderFooterDesign(tools: HeaderFooterTools, model: DocumentModel, kind: HeaderFooterKind, design: HeaderFooterDesign, newId: () => string, sectionIndex?: number, slot?: HeaderFooterSlot, labels?: {
    title: string;
    author: string;
    date: string;
}): DocumentModel;
/**
 * Insert > Header or Footer > Remove: drops every header (or footer) story of the section, so it
 * has none of its own; the references leave the section's properties when the document is saved.
 */
export declare function withoutHeaderFooter(tools: HeaderFooterTools, model: DocumentModel, kind: HeaderFooterKind, sectionIndex?: number): DocumentModel;
