import type { PptxEmbeddedFont, PptxSlide } from 'ooxml-core/pptx';
import { type WebfontFace, type WebfontRun } from 'ooxml-core/text';
/** How long the wait may last before the deck is shown with stand-in faces. */
export declare const DECK_WEBFONT_TIMEOUT_MS = 150;
/** How long the wait lasts before progress is reported. */
export declare const DECK_WEBFONT_PROGRESS_DELAY_MS = 400;
/** How long a download still running when the deck is shown keeps being reported. */
export declare const DECK_WEBFONT_FOLLOW_MS = 8000;
/** Progress of the wait, by webfont family (the names the stylesheet serves). */
export interface DeckWebfontProgress {
    /** Families whose faces have all loaded or failed. */
    loaded: number;
    total: number;
    /** Every family being downloaded, in deck order. */
    families: readonly string[];
}
/** Outcome of {@link prepareDeckWebfonts}. */
export interface DeckWebfontReadiness {
    /** The stylesheet the binding's `<link>` now points at, or `null`. */
    href: string | null;
    /** Webfont families the deck waited for (canonical catalogue names). */
    families: readonly string[];
    /** Referenced families with no installed, embedded or catalogue face. */
    unavailable: readonly string[];
    /** The wait ended at `timeoutMs` with faces still downloading. */
    timedOut: boolean;
}
export interface PrepareDeckWebfontsOptions {
    document: Document;
    /** The binding's managed `<link>` id (the one its webfont effect syncs). */
    linkId: string;
    /** The slides the binding's webfont effect will read, so both resolve one href. */
    slides: readonly PptxSlide[];
    embeddedFonts: readonly PptxEmbeddedFont[];
    /** From `resolveGoogleFontsCss2Base`; `null` disables the fallback and the wait. */
    googleFontsBase: string | null;
    /**
     * Download progress, reported from `progressDelayMs` on (also after the
     * promise has resolved) and once more as `null` when the download is over.
     */
    onProgress?: (progress: DeckWebfontProgress | null) => void;
    timeoutMs?: number;
    progressDelayMs?: number;
    followMs?: number;
    isLocallyInstalled?: (family: string) => boolean;
    /**
     * The viewer's host fonts (`createPptxHostFonts`): awaited, at most `HOST_FONTS_WAIT_MS`,
     * before anything else, also when downloads are off.
     */
    hostFonts?: {
        readonly ready: Promise<unknown>;
    } | null | undefined;
}
/**
 * The faces the slides draw in `candidates`, by served family, and the
 * candidates the catalogue does not serve.
 */
export declare function collectDeckWebfontFaces(slides: readonly PptxSlide[], candidates: readonly string[]): {
    faces: Map<string, WebfontFace[]>;
    unavailable: string[];
};
/** Every text run the slides draw, for the shared webfont loader. */
export declare function collectDeckWebfontRuns(slides: readonly PptxSlide[]): WebfontRun[];
/**
 * Start the deck's webfont download from its bytes, before parsing (see `ooxml-ui`'s
 * `prefetchWebfonts`). Each binding calls this with the same `linkId` and base it later passes to
 * {@link prepareDeckWebfonts}. Returns the early href, or `null`; never throws.
 */
export declare function prefetchDeckWebfonts(options: {
    document: Document;
    linkId: string;
    bytes: Uint8Array | ArrayBuffer;
    googleFontsBase: string | null;
}): string | null;
/**
 * Inject the deck's webfont stylesheet and wait (bounded) for the faces its
 * slides draw, as described in the module comment. Never rejects.
 */
export declare function prepareDeckWebfonts(options: PrepareDeckWebfontsOptions): Promise<DeckWebfontReadiness>;
//# sourceMappingURL=deck-webfont-readiness.d.ts.map