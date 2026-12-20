/**
 * Word's webfont fallback: the `googleFonts` option of `<docx-editor>` when the host sets it,
 * otherwise the reader's Trust Center choice (`font-downloads.ts`, off until turned on), joined by
 * the shared `effectiveFontDownloads` rule. When on, the families a document draws that the reader has neither installed nor embedded
 * (a document's embedded fonts, `w:embed*`, are registered from its own package first and count as
 * embedded: nothing is requested for them) are requested
 * from the Google Fonts CSS2 API, or the host's mirror, through one managed `<link>` per editor;
 * a family the catalogue does not serve under its own name ("Calibri") is requested as its
 * metric-compatible clone ("Carlito"), which Word's font stacks (`cssFontStack`) already list
 * after the document font in both measurement and paint.
 *
 * Which runs and families is `collectDocxWebfontRuns` (core); the browser side is
 * `fonts/webfonts`. This module only joins them to the element's option.
 *
 * @module docx/docx-webfonts
 */
import type { DocumentModel } from 'ooxml-core/docx';
import type { Transaction } from 'prosemirror-state';
import { type GoogleFontsOption } from 'ooxml-core/text';
import { type WebfontReadiness } from '../fonts/webfonts-browser.js';
import type { PrepareWebfontsOptions } from '../fonts/webfont-request.js';
import { DocxEmbeddedFonts } from './embedded-fonts.js';
/** Prefix of each editor's managed `<link>` id (`docx-editor-webfonts-1`, ...). */
export declare const DOCX_WEBFONT_LINK_PREFIX = "docx-editor-webfonts";
/** The CSS2 base `option` requests, or `null` (off). Unset is off in Word. */
export declare function docxGoogleFontsBase(option: GoogleFontsOption | undefined): string | null;
export type DocxWebfontWaitOptions = Pick<PrepareWebfontsOptions, 'timeoutMs' | 'progressDelayMs' | 'onProgress' | 'isLocallyInstalled'>;
/**
 * Whether `transactions` only replaced content (typing, deleting, pasting, splitting paragraphs,
 * and undoing any of them): no mark, attribute or wrapping step that could pick a new font.
 */
export declare function replacesTextOnly(transactions: readonly Transaction[]): boolean;
/** How long editing must pause before the document's fonts are checked again. */
export declare const WEBFONT_REFRESH_DELAY_MS = 400;
/**
 * One editor's webfont state: the host's option and its own `<link>`, so two editors on a page
 * (the suite's tabs) never replace each other's stylesheet.
 */
export declare class DocxWebfonts {
    #private;
    /** The host's `googleFonts` value; unset leaves the choice to the reader. */
    option: GoogleFontsOption | undefined;
    readonly linkId: string;
    /** The faces the open document embeds, registered for as long as it is open. */
    readonly embedded: DocxEmbeddedFonts;
    /** The CSS2 base the loader uses: the host's value, else the reader's Trust Center choice. */
    base(): string | null;
    /**
     * Point this editor's `<link>` at the faces `model` needs and wait (bounded) for them; with
     * the option off the `<link>` is removed and nothing is requested. Never rejects.
     */
    prepare(doc: Document | undefined, model: DocumentModel, wait?: DocxWebfontWaitOptions): Promise<WebfontReadiness>;
    /**
     * Requests newly picked fonts while editing without touching the stylesheet when the document's
     * font set has not changed. Never rejects.
     */
    refreshIfChanged(doc: Document | undefined, model: DocumentModel): Promise<WebfontReadiness>;
    /**
     * {@link refreshIfChanged} after an edit. Collecting the runs walks the whole document, too slow
     * to repeat on every keystroke of a long one, so typed, deleted and pasted text (`immediate`
     * false) is checked once editing pauses, on an idle callback: a face new text needs is still
     * requested a moment after the pause. A picked font or style (`immediate`) is requested at once.
     * `model` is read when the check runs; `undefined` (the editor has gone) skips it.
     */
    refreshAfterEdit(doc: Document | undefined, model: () => DocumentModel | undefined, immediate: boolean): void;
    /**
     * Start downloading the faces `bytes` declares before it is parsed (see `prefetchWebfonts`),
     * so they are usually ready when {@link prepare} waits. Never throws.
     */
    prefetch(doc: Document | undefined, bytes: Uint8Array | ArrayBuffer): void;
    /** Whether this editor's `<link>` (or its early `-prefetch` one) is in `doc`. */
    linked(doc: Document | undefined): boolean;
}
/** What {@link refreshDocxWebfonts} needs from the editor. */
export interface DocxWebfontHost {
    readonly element: HTMLElement;
    readonly webfonts: DocxWebfonts;
    readonly model: DocumentModel;
    readonly shell: {
        printLayout?: {
            remeasure(): void;
        };
    };
}
/**
 * Bring the webfonts up to date for the document already on screen (a document set without
 * `load`, or the option changed). Faces that arrive fire `document.fonts` `loadingdone`, on which
 * Print Layout measures again and the run decorations refresh; a stylesheet that was removed
 * takes its faces away without that event, so Print Layout is told to measure again here.
 */
export declare function refreshDocxWebfonts(host: DocxWebfontHost): Promise<void>;
/** The Trust Center toggle as File > Options shows it: the host's value, locked, or the reader's. */
export declare function fontDownloadOptions(webfonts: DocxWebfonts): {
    allowFontDownloads: boolean;
    fontDownloadsLocked: boolean;
};
/**
 * Records the reader's choice and applies it to the open document at once: on requests its
 * fonts, off removes the stylesheets and measures again. A host's value wins, so nothing changes
 * then.
 */
export declare function setFontDownloads(host: DocxWebfontHost, allow: boolean): void;
