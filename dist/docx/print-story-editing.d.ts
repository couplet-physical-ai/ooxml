import type { DocumentModel } from 'ooxml-core/docx';
import type { PartsController } from './parts-controller.js';
import type { EditorLocale } from './localization.js';
export interface PrintStoryHost {
    /** The `.dve-print-pages` element. */
    pages: HTMLElement;
    parts: Pick<PartsController, 'editOnPage' | 'closeOpenStory'>;
    model(): DocumentModel;
    printActive(): boolean;
    /** `page` is the zero-based index of the page the open editor lives on. */
    holdLayout(held: boolean, page?: number): void;
    /** The interface language, for the story tabs `customization.headerFooterCues` draws. */
    locale?(): EditorLocale;
}
/**
 * Double-clicking a page's header or footer area edits it in place, as in Word: the body dims, the
 * Header & Footer ribbon tab appears, and Escape or a double-click on the body closes it.
 */
export declare function attachPrintStoryEditing(host: PrintStoryHost): () => void;
