import type { DocumentModel, HeaderFooterContent, HeaderFooterSlots } from 'ooxml-core/docx';
import { type HeaderFooterKind, type HeaderFooterSlot } from './header-footer-commands.js';
/** Missing references inherit independently for each story, as in Word. */
export declare function effectiveHeaderFooter(model: DocumentModel, index: number, kind: HeaderFooterKind, slot: HeaderFooterSlot): HeaderFooterContent | undefined;
export declare function effectiveSlots(model: DocumentModel, index: number, kind: HeaderFooterKind): HeaderFooterSlots;
export declare function withHeaderFooterLink(model: DocumentModel, index: number, kind: HeaderFooterKind, slot: HeaderFooterSlot, linked: boolean): DocumentModel;
