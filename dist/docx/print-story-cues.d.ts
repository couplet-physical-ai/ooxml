import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorLocale } from './localization.js';
/** Set on the Print Layout pages by `customization.headerFooterCues`. */
export declare const HEADER_FOOTER_CUES = "dve-print-header-footer-cues";
/**
 * Marks every page's header and footer while one is open, as Word does: a dashed line where the
 * story meets the body and a tab naming it ("First page header", "-Section 2-" when the document
 * has several sections). `open` is the story being edited, whose tab is drawn as the active one.
 */
export declare function addStoryCues(sheet: HTMLElement, model: DocumentModel, locale: EditorLocale, open?: {
    sheet: HTMLElement;
    kind: 'headers' | 'footers';
}): void;
export declare function removeStoryCues(root: ParentNode): void;
