/**
 * The webfont fallback of `<xlsx-editor>` (the `googleFonts` property): for workbook fonts the
 * reader has neither installed nor embedded, one managed `<link>` loads the face the bundled
 * Google Fonts catalogue serves (or its verified metric-compatible clone, which every workbook
 * font stack lists right after the font, see `workbookFontFamily`). Who decides is the shared
 * rule (`fonts/font-download-policy`): the host's value when it set one, otherwise the reader's
 * Trust Center choice (`font-downloads.ts`), which is off until the reader turns it on.
 *
 * A file opened with `load()` waits (bounded, see `prepareWebfonts`) before it is shown, while
 * `loading` is true; a workbook assigned directly is shown at once. Either way, once faces arrive
 * (also later, through `document.fonts` `loadingdone` or host fonts any editor of the page added
 * or removed, while connected) the grid measures text again and repaints, keeping the selection,
 * the scroll and an edit in progress.
 *
 * @module xlsx/webfonts
 */
import type { Workbook } from 'ooxml-core/xlsx';
import { type GoogleFontsOption } from 'ooxml-core/text';
import { type WebfontReadiness } from '../fonts/webfonts-browser.js';
/** Id of the first editor's managed stylesheet link; later editors add `-2`, `-3`... */
export declare const XLSX_WEBFONT_LINK_ID = "xlsx-editor-webfonts";
export interface XlsxWebfontsHost {
    readonly host: HTMLElement;
    /** The workbook on screen. */
    workbook(): Workbook | undefined;
    /** Measures text again and repaints (the grid's `remeasure`). */
    remeasure(): void;
}
export declare class XlsxWebfonts {
    #private;
    /** The host's `googleFonts` value, as given. */
    option: GoogleFontsOption | undefined;
    /** This editor's managed `<link>` id (one per editor, so two editors never fight over it). */
    readonly linkId: string;
    constructor(owner: XlsxWebfontsHost);
    /** The option the loader uses: the host's value when set, else the reader's choice. */
    effective(): GoogleFontsOption;
    /** The value the Trust Center toggle shows read-only, or `undefined` when the reader decides. */
    lock(): boolean | undefined;
    /** Whether the Trust Center toggle is on: the host's locked value, else the reader's choice. */
    allowed(): boolean;
    /** The reader's Trust Center choice: stored, and applied to the open workbook at once. */
    setReaderAllows(allow: boolean): void;
    /** The CSS2 base the option requests, or `null` when the fallback is off (the default). */
    base(): string | null;
    /**
     * After the host value or the reader's choice changed: on, prepare the open workbook's faces
     * and measure again; off, remove the stylesheets and repaint with installed or substitute fonts.
     */
    apply(): void;
    /**
     * Start downloading the faces the file declares before it is parsed (see `prefetchWebfonts`),
     * so they are usually ready when {@link prepare} waits. Never throws.
     */
    prefetch(bytes: Uint8Array | ArrayBuffer): void;
    /**
     * Injects the stylesheet for the workbook's missing fonts and waits (bounded) for their faces.
     * Off, it removes this editor's link. Never rejects; one wait per workbook and base.
     */
    prepare(workbook: Workbook): Promise<WebfontReadiness>;
    /**
     * After a workbook edit (such as picking a new font): requests newly referenced faces when the
     * workbook's font set changed, and remeasures once they arrive.
     */
    refresh(workbook: Workbook | undefined): void;
    /**
     * A workbook is on screen (opened, assigned, or the option changed): prepare its faces when
     * that has not happened yet, and measure again once they arrive.
     */
    shown(workbook: Workbook | undefined): void;
    /** Coalesces face arrivals into one remeasure per frame while connected. */
    schedule(): void;
    /**
     * Listens for faces that arrive after the bounded wait (any font the grid draws) and for host
     * fonts added or removed by any editor of the page (`onFontSetChange`).
     */
    connect(): void;
    disconnect(): void;
}
