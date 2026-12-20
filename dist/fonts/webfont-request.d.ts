import { type WebfontRun, type WebfontServeOptions } from 'ooxml-core/text';
import { type WebfontProgress, type WebfontReadiness } from './webfonts-browser.js';
/** The CSS2 fragments for the candidates, recording each match in the session cache. */
export declare function matchWebfontFragments(candidates: readonly string[], options?: WebfontServeOptions): string[];
/** The stylesheet href for the candidates, or `null` (also when `base` is `null`: off). */
export declare function webfontHref(candidates: readonly string[], base: string | null, options?: WebfontServeOptions): string | null;
export interface PrefetchWebfontsOptions {
    document: Document;
    /** The product's managed `<link>` id; the early stylesheet takes `<id>-prefetch`. */
    linkId: string;
    /** The file as it arrived, before parsing. */
    bytes: Uint8Array | ArrayBuffer;
    /** From `resolveGoogleFontsCss2Base`; `null` (off) removes any early stylesheet. */
    base: string | null;
    isLocallyInstalled?: (family: string) => boolean;
    /** Request measured look-alikes rather than metric clones (see `WebfontServeOptions`). */
    lookAlikes?: boolean;
}
/**
 * Start downloading a file's webfonts before it is parsed. The families its package declares
 * (themes, styles, font table; `ooxml-core/opc` `readDeclaredFonts`) that are neither embedded nor
 * installed, and that the catalogue serves, go into an early stylesheet under its own link id, so
 * the browser fetches the CSS while the parse runs and the faces are usually ready by the time
 * {@link prepareWebfonts} waits for them. The exact stylesheet the product builds afterwards from
 * the runs it draws is a separate link, so neither replaces the other's `@font-face` rules
 * mid-load. Font files are only downloaded for faces the page actually uses. Returns the early
 * href, or `null`. Never throws.
 */
export declare function prefetchWebfonts(options: PrefetchWebfontsOptions): string | null;
export interface PrepareWebfontsOptions {
    document: Document;
    /** The product's managed `<link>` id. */
    linkId: string;
    /** The document's text, reduced to runs. */
    runs: readonly WebfontRun[];
    /** Families the document embeds with usable files. */
    embedded?: Iterable<string>;
    /** From `resolveGoogleFontsCss2Base`; `null` turns the fallback and the wait off. */
    base: string | null;
    onProgress?: (progress: WebfontProgress) => void;
    timeoutMs?: number;
    progressDelayMs?: number;
    isLocallyInstalled?: (family: string) => boolean;
}
/**
 * Inject the stylesheet for the runs' missing families and wait (bounded) for the faces they
 * draw. Never rejects: the wait ends when every face loaded or failed, the stylesheet failed
 * (offline, blocked by policy) or `timeoutMs` passed. Progress is reported only after
 * `progressDelayMs`, so a fast or cached load shows nothing.
 */
export declare function prepareWebfonts(options: PrepareWebfontsOptions): Promise<WebfontReadiness>;
