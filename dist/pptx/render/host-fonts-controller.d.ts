/**
 * The `fonts` option of every PowerPoint binding, over the shared `createHostFonts`
 * (`fonts/host-fonts.ts`, which Word, Excel and Visio use too).
 *
 * A binding creates one {@link createPptxHostFonts} per viewer, calls {@link PptxHostFonts.update}
 * with the option whenever it may have changed (an equal list is ignored, so a framework that
 * passes a new array each render costs nothing), passes the object to `prepareDeckWebfonts`
 * (`hostFonts`) so a loaded deck is shown only once the faces are registered, passes it to
 * `runPdfExport` (`hostFonts`) so the PDF embeds the host's files, and calls
 * {@link PptxHostFonts.dispose} on teardown, which removes the faces it added.
 *
 * When an update changes the registered faces, the settle is deterministic and needs no
 * `loadingdone`: the helper announces the change on the `FontFaceSet`
 * (`FONT_SET_CHANGE_EVENT`), on which every font-keyed measurement cache is dropped
 * (`font-measure-reset.ts`) and the marked runs and paragraphs settle again; then this object
 * drops the caches once more, brings the binding's WordArt outline cache in line with the host
 * files (a removed file's outlines leave it, a new one replaces what it held for that face, and
 * glyphs traced from the browser's rendering repaint) and calls `onChange` with the families,
 * which the binding offers in its font picker.
 *
 * @module render/host-fonts-controller
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import { hostFontsSettled, type HostFontsOption, type HostFontsResult } from '../../fonts/host-fonts.js';
/** How long a loaded deck waits for host fonts before it is shown with stand-in faces. */
export { HOST_FONTS_WAIT_MS } from '../../fonts/host-fonts.js';
/** What {@link createPptxHostFonts} needs from a binding's `GlyphOutlineFontCache`. */
export interface HostFontOutlineCache {
    registerFontBytes(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean;
    /** Release one registration of a file (`GlyphOutlineFontCache.unregisterFontBytes`). */
    unregisterFontBytes?(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean;
    /** Repaint glyphs traced from the browser's rendering (`notifyFontsChanged`). */
    notifyFontsChanged?(): void;
}
export interface PptxHostFontsOptions {
    /** The set the faces join (default: `document.fonts`). */
    target?: FontFaceSet | (() => FontFaceSet | null | undefined);
    /** The binding's WordArt outline cache, so warped text traces the host's own glyphs. */
    outlineCache?: HostFontOutlineCache | null;
    /** Called after a change settled and the caches were dropped, with the loaded families. */
    onChange?: (families: readonly string[]) => void;
}
/** One viewer's host fonts (see the module comment). */
export interface PptxHostFonts {
    /** Apply the option. Never rejects; an equal list keeps the current registration. */
    update(fonts: HostFontsOption): Promise<HostFontsResult>;
    /** The latest update, settled (with the caches dropped when it changed anything). */
    readonly ready: Promise<HostFontsResult>;
    /** Families registered and loaded. */
    readonly families: readonly string[];
    /** The host files a PDF can embed (byte entries and local `data:`/`blob:` URL entries). */
    pdfFonts(): Promise<PdfFontFile[]>;
    /** The loaded entries as `@font-face` rules (URL entries and byte entries; not `FontFace`s). */
    fontFaceRules(): string[];
    /** Remove every face this object added and stop following the option. Idempotent. */
    dispose(): void;
}
/** The font families a picker offers: the host's first, then the session's own, once each. */
export declare function mergeHostFontFamilies(host: readonly string[] | null | undefined, custom: readonly string[] | null | undefined): string[];
/**
 * Wait (at most `timeoutMs`) for `hostFonts` to settle: the shared `hostFontsSettled`. A face
 * still loading after that swaps in when it arrives, through the same change path as an update.
 */
export declare const waitForHostFonts: typeof hostFontsSettled;
/** One viewer's host fonts (see the module comment). */
export declare function createPptxHostFonts(options?: PptxHostFontsOptions): PptxHostFonts;
//# sourceMappingURL=host-fonts-controller.d.ts.map