/**
 * host-fonts.ts: font files a host application supplies to an editor, the `fonts` option of
 * `<docx-editor>`, `<xlsx-editor>`, `<visio-viewer>` and every PowerPoint binding.
 *
 * The products ship no fonts, so a document set in a licensed face draws in a substitute unless
 * the device has it. A host that holds the files hands them over once: each entry is the
 * `PdfFontFile` shape `exportDocxPdf` takes (`{ family, data, bold?, italic? }`), a ready
 * `FontFace`, or a URL source (`{ family, src }`, PowerPoint's original form). They are added to
 * the page's `FontFaceSet` before the product lays text out, so measurement, painting, printing
 * and the PDF export (which embeds the byte entries) all use the same faces and break lines the
 * same way.
 *
 * {@link createHostFonts} owns its registrations: a face it added is removed when the option
 * changes or the editor is disposed, a `FontFace` the host had already added stays, and an entry
 * repeated by value (the same family, style and bytes, as a framework re-render passes) is
 * registered once. The promise of {@link HostFonts.set} settles when every face has loaded or
 * failed and says whether anything changed; the set then also receives
 * {@link FONT_SET_CHANGE_EVENT}, so a product measures again on that signal instead of waiting for
 * a `loadingdone` event that a face built from bytes never fires.
 *
 * Nothing is persisted and nothing is fetched except a URL source the host itself names.
 *
 * @module fonts/host-fonts
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';
export { isFontFace, isFontSourceUrl, isHostFontBytes, sameHostFonts, type FontUrlSource, type HostFont, type HostFontsOption, } from './host-font-keys.js';
import { type HostFont, type HostFontsOption } from './host-font-keys.js';
export { announceFontSetChange, FONT_SET_CHANGE_EVENT, HOST_FONTS_WAIT_MS, hostFontsSettled, loadFontFace, onFontSetChange, } from './font-set-events.js';
/** What a settled {@link HostFonts.set} reports. */
export interface HostFontsResult {
    /**
     * Whether the registered faces differ from those the product last laid text out with, so it
     * must measure again. Only the latest call reports a change; one overtaken by a later call
     * reports `false` and leaves it to that call.
     */
    changed: boolean;
    /** Families registered and loaded, in option order, without duplicates. */
    families: string[];
    /** Families of entries that could not be loaded (not a font, or an unreachable URL). */
    failed: string[];
}
/** One editor's host fonts. */
export interface HostFonts {
    /**
     * Replace the registered fonts with `fonts`: faces no longer listed are removed at once, new
     * ones are loaded and added. Never rejects.
     */
    set(fonts: HostFontsOption): Promise<HostFontsResult>;
    /** The latest {@link set}, settled; resolves at once when nothing was ever set. */
    readonly ready: Promise<HostFontsResult>;
    /** Families registered and loaded. */
    readonly families: readonly string[];
    /**
     * The current entries as files a PDF can embed: every byte entry, and URL entries whose source
     * is local (`data:` or `blob:`; nothing is downloaded). `FontFace` entries hold no bytes the
     * page can read, so they are not included.
     */
    pdfFonts(): Promise<PdfFontFile[]>;
    /**
     * What a print frame can use: the files {@link pdfFonts} gives, then the `FontFace` entries as
     * the host's own objects, which a frame adds to its set (`frame-fonts.ts`).
     */
    printFonts(): Promise<HostFont[]>;
    /** Remove every face this object added. Idempotent; a later {@link set} registers nothing. */
    dispose(): void;
}
/** Options of {@link createHostFonts}. */
export interface HostFontsOptions {
    /**
     * Whether this is an editor's own registration (default true): it dispatches
     * {@link FONT_SET_CHANGE_EVENT} on the set after a change, and names its families for the
     * webfont lookup from the moment {@link HostFonts.set} is called (`font-set-events.ts`), so no
     * product requests a family the host supplies from Google Fonts while its file loads. A caller
     * that registers faces only as part of loading a document, and lays that document out itself
     * afterwards, turns it off so the document being replaced is not laid out again for nothing,
     * as does a copy registered in a print frame or a worker.
     */
    announce?: boolean;
}
/**
 * One editor's host fonts, added to `target` (default: the ambient `document.fonts`; pass the
 * element's `ownerDocument.fonts` getter so an editor in another frame uses its own set).
 */
export declare function createHostFonts(target?: FontFaceSet | (() => FontFaceSet | null | undefined), options?: HostFontsOptions): HostFonts;
/**
 * The PDF fonts for an export: the host's files first (so a host face wins over the page's own),
 * then `extra`, without a second file for the same family and style.
 */
export declare function mergePdfFonts(host: readonly PdfFontFile[], extra: readonly PdfFontFile[]): PdfFontFile[];
