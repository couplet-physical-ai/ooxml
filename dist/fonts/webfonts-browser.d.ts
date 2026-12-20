/**
 * The browser side of the webfont fallback every product shares: whether a family is installed,
 * the managed `<link>` for the CSS2 stylesheet, and a bounded wait for the faces a document draws.
 * Which families to request and how is `ooxml-core/text` (`text/webfonts`); a product reduces its
 * model to `WebfontRun`s and calls {@link prepareWebfonts} between parsing and showing (or
 * relaying out) a document.
 *
 * The catalogue half (which families to request, the stylesheet, the wait) is
 * `webfont-request.ts`; `webfonts.ts` exports both.
 *
 * Moved from PowerPoint's `render/google-webfonts.ts`, `google-webfonts-link.ts` and
 * `deck-webfont-readiness.ts`, which now delegate here.
 *
 * @module fonts/webfonts-browser
 */
import { type WebfontFace, type WebfontRun } from 'ooxml-core/text';
/**
 * How long a loaded document may wait for its webfonts before it is shown with stand-in faces:
 * about the browser's own block period for `font-display: swap`. Cached faces arrive well inside
 * it; a first download on a slow network does not hold the document back, and a face that arrives
 * later is laid out again in place (each product listens for `document.fonts` `loadingdone`).
 * Waiting longer to avoid one reflow keeps the reader looking at a loading screen.
 */
export declare const WEBFONT_TIMEOUT_MS = 150;
/** How long the wait lasts before progress is reported. */
export declare const WEBFONT_PROGRESS_DELAY_MS = 400;
/**
 * Best-effort "is this family available without any network fetch?". `document.fonts.check`
 * cannot answer it (Chromium reports any unmatched quoted family as loaded), so a test string is
 * measured on a canvas with `<family>, <fallback>` and with `<fallback>` alone: an installed family
 * differs for at least one fallback class. A false negative only loads a face that was not needed.
 */
export declare function isFontFamilyInstalledLocally(family: string): boolean;
/** The id of the early stylesheet {@link prefetchWebfonts} adds beside a product's link. */
export declare const prefetchLinkId: (linkId: string) => string;
/**
 * Point the managed `<link id>` at `href`, untouched when it already does; `null` removes it, and
 * with it the early stylesheet {@link prefetchWebfonts} added for the same product, so turning
 * downloads off leaves nothing behind.
 */
export declare function syncGoogleWebfontStylesheet(doc: Document, id: string, href: string | null): HTMLLinkElement | null;
/** Records a family the catalogue served, so the canvas check never drops it again. */
export declare function markWebfontResolved(family: string): void;
/** Reset the session cache (test isolation). */
export declare function resetWebfontSessionCache(): void;
/** Stable fingerprint of a document's webfont runs and base URL, for detecting font edits. */
export declare function webfontRunsKey(base: string, runs: readonly WebfontRun[]): string;
/**
 * The families to look up: neither embedded nor installed (and not already resolved), nor named
 * by a host's `fonts` option, which counts from the moment it is set, loaded or not
 * (`font-set-events.ts`).
 */
export declare function selectWebfontCandidates(families: Iterable<string>, embedded?: Iterable<string>, isLocallyInstalled?: (family: string) => boolean): string[];
/**
 * Called once a load has parsed (both {@link prepareWebfonts} and PowerPoint's
 * `prepareDeckWebfonts` do): the early stylesheet stops being pending, so a later
 * `syncGoogleWebfontStylesheet(id, null)` removes it, and with downloads off it goes at once.
 */
export declare function settlePrefetchedWebfonts(doc: Document, linkId: string, base: string | null): void;
/** Progress of the wait, by webfont family (the names the stylesheet serves). */
export interface WebfontProgress {
    loaded: number;
    total: number;
    families: readonly string[];
}
export interface WebfontReadiness {
    /** The stylesheet the managed `<link>` now points at, or `null`. */
    href: string | null;
    /** Webfont families waited for (canonical catalogue names). */
    families: readonly string[];
    /** Referenced families with no installed, embedded or catalogue face. */
    unavailable: readonly string[];
    /** The wait ended at the timeout with faces still downloading. */
    timedOut: boolean;
}
/**
 * The bounded wait shared with PowerPoint's deck loader.
 *
 * Without `followMs`, a face still downloading when the wait ends reports nothing more (the
 * document is shown and swaps the face in silently). With it, the download keeps being reported
 * after the wait returns, from `progressDelayMs` until every face has loaded or failed, the
 * stylesheet failed, or `followMs` passed; `onProgressEnd` then runs once, when anything was
 * reported, so a host can show the download (a status bar item) and clear it again.
 */
export declare function waitForFaces(link: HTMLLinkElement, fontSet: FontFaceSet, faces: ReadonlyMap<string, readonly WebfontFace[]>, families: readonly string[], context: {
    href: string | null;
    unavailable: readonly string[];
    timeoutMs: number;
    progressDelayMs: number;
    onProgress?: (progress: WebfontProgress) => void;
    followMs?: number;
    onProgressEnd?: () => void;
}): Promise<WebfontReadiness>;
