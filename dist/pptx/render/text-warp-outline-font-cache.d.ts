/**
 * Best-effort glyph-outline font source for `text-warp-glyph-outline.ts`.
 *
 * Parses actual font FILES (TrueType/CFF) with `opentype.js` so a WordArt
 * envelope glyph can be warped as its real outline instead of an affine
 * approximation of its bounding box (see that module's doc comment). Outlines
 * are obtainable from two places, matching CLAUDE.md's Rule 2 "pure decision
 * function" shape: this module only ever produces a `Font | undefined`
 * lookup, never touches the DOM, and never decides how a binding renders.
 *
 *  - Embedded fonts (`PptxEmbeddedFont[]`): the deck's own loader holds
 *    the font parts in memory and decodes a variant on first read (see
 *    `embedded-fonts.ts`'s `resolveEmbeddedFontClearBytes`), so parsing is
 *    synchronous and needs no network round-trip. It happens on the first
 *    lookup of that variant.
 *  - Catalogue webfonts (Google Fonts): the family's actual `.woff2` bytes
 *    are fetched separately from the `<link rel=stylesheet>` each binding
 *    already injects for on-screen text (see
 *    `text-warp-outline-webfont-fetch.ts`), since the stylesheet alone
 *    carries no usable glyph geometry.
 *
 * A font this cache cannot resolve (parse failure, unknown family, a webfont
 * fetch still in flight, or a system font with no file the browser exposes at
 * all) simply has no entry: {@link createGlyphOutlineLookup} then traces the
 * glyph the browser renders instead (`text-warp-glyph-trace.ts`), and only
 * without a DOM canvas does the layout fall back to an affine fit.
 *
 * `opentype.js` itself is loaded on demand (`text-warp-opentype-parser.ts`):
 * registered fonts wait in the cache until an envelope glyph asks for their
 * family, which starts the one shared import. Until it lands that glyph is
 * traced as above; the cache then parses the fonts lookups asked for and
 * notifies its {@link GlyphOutlineFontCache.subscribe} listeners so bindings
 * repaint with the file's outlines. Decks without envelope WordArt never load
 * the parser, and never decode an embedded font for it.
 */
import type { Font } from 'opentype.js';
import type { PptxEmbeddedFont } from 'ooxml-core/pptx';
import { type ReleaseEmbeddedFonts } from './glyph-outline-font-registration.js';
export { createGlyphOutlineLookup, extractGlyphOutlineCommands, type GlyphOutlineCacheFontSpec, } from './text-warp-glyph-outline-lookup.js';
/**
 * Caches parsed `opentype.js` fonts by `(family, bold, italic)`.
 *
 * A binding constructs one instance per loaded deck, calls
 * {@link registerEmbeddedFonts} as soon as the deck's embedded fonts are
 * known, optionally feeds it webfont bytes as they arrive via
 * {@link registerFontBytes}, passes `.get(...)` into `buildGlyphEnvelope`'s
 * `getOutlineFont` option, and repaints when a {@link subscribe} listener
 * fires.
 *
 * Registering an embedded font only records it: its bytes are decoded, its
 * typeface judged (see `isEmbeddedTypefaceTrusted`) and its file parsed the
 * first time its `(family, bold, italic)` is looked up, which only text that
 * draws glyph outlines does. Webfont bytes parse on arrival once the parser
 * is loaded; before that they are kept with the key's other candidates.
 * Either way, lookups answer exactly as if every registered font had been
 * parsed on arrival. Listeners fire (once per microtask) when a font is
 * parsed for a family a lookup already missed, so a glyph drawn by the
 * fallback gets its outline. Until they are looked up the embedded fonts
 * belong to their deck: the release {@link registerEmbeddedFonts} returns
 * drops the ones never looked up (see `glyph-outline-font-registration.ts`).
 * Every {@link GlyphOutlineFontCache.registerFontBytes} of a file is an owner
 * of it (two viewers on one page may hand over the same host font), and each
 * {@link GlyphOutlineFontCache.unregisterFontBytes} releases one: a file leaves
 * only with its last owner, parsed or still waiting for the parser. When it was
 * the key's font, the key falls back to its newest remaining file, then to the
 * deck's embedded font for that face (the one parsed before the file came, or
 * one of a deck still registered, read again), and otherwise lookups miss again, so a repaint traces the glyph
 * the browser now draws; the listeners are told.
 * {@link GlyphOutlineFontCache.notifyFontsChanged} tells the listeners that the
 * page's faces changed (host fonts added or removed), so glyphs traced from the
 * browser's rendering are drawn again. A drawn glyph thus never keeps the
 * outline of a face the page stopped using.
 */
export declare class GlyphOutlineFontCache {
    private readonly fonts;
    private readonly sources;
    private readonly files;
    private readonly embeddedFonts;
    private readonly decks;
    private readonly attempted;
    /**
     * Registered embedded candidates per key, in registration order and grouped
     * by deck, with nothing read from them yet. A key's embedded candidates are
     * always older than its {@link pendingBytes}: an embedded font is not
     * recorded for a key that already has bytes, as it would not have been
     * parsed on arrival.
     */
    private readonly pendingEmbedded;
    /**
     * Webfont bytes registered before the parser loaded, oldest first. Every
     * candidate is kept until one parses: a later registration only replaces an
     * earlier one if it parses, exactly as when each is parsed on arrival.
     */
    private readonly pendingBytes;
    /** Keys a lookup missed: parsing one later changes what a repaint draws. */
    private readonly missed;
    private readonly listeners;
    private revision;
    private notifyQueued;
    private loading;
    /**
     * Call `listener` when a newly parsed font makes an outline available that
     * an earlier lookup could not use. Returns the unsubscribe function. Shaped
     * for `useSyncExternalStore`.
     */
    readonly subscribe: (listener: () => void) => (() => void);
    /** A number that changes each time {@link subscribe} listeners are notified. */
    readonly getSnapshot: () => number;
    /**
     * Load the parser if needed and parse every waiting font, embedded ones
     * included, so later lookups resolve synchronously. Await it before a
     * render that must use font-file outlines on its first pass. Rejects if the
     * parser cannot be loaded; the waiting fonts are kept, so a later call
     * retries. The load a lookup starts on its own parses only the fonts that
     * lookups asked for, so other embedded fonts stay undecoded.
     */
    preload(): Promise<void>;
    /**
     * The parsed font for `(family, bold, italic)`, or `undefined` if unavailable.
     * Missing a font whose candidates wait for the parser starts loading it.
     */
    get(family: string | undefined, bold: boolean | undefined, italic: boolean | undefined): Font | undefined;
    /**
     * True once a parse of this `(family, bold, italic)` was attempted, whether
     * or not it resolved. With the parser loaded this settles the key's waiting
     * candidates first, like a lookup; before that they are not attempts yet.
     */
    hasAttempted(family: string, bold: boolean, italic: boolean): boolean;
    /**
     * Record every embedded font for outline lookups, no network involved and
     * nothing decoded yet. Safe to call repeatedly (e.g. once per render) with
     * the same list: a list already registered is not recorded again, and
     * already-resolved or already-failed entries are skipped. Typefaces whose
     * files do not match them are skipped too (see
     * `isEmbeddedTypefaceTrusted`), exactly as for `@font-face`. A font for a
     * key a lookup already missed is parsed now if the parser is loaded, and
     * otherwise starts loading it.
     *
     * Returns the release for this deck: call it when the deck is closed or
     * replaced to drop its fonts that were never looked up, so the cache stops
     * holding them. Fonts already parsed stay cached, as before.
     */
    registerEmbeddedFonts(fonts: readonly PptxEmbeddedFont[]): ReleaseEmbeddedFonts;
    /**
     * Register raw bytes fetched separately for `(family, bold, italic)` (see
     * `text-warp-outline-webfont-fetch.ts`). Returns whether parsing
     * succeeded; a caller that owns re-rendering can use this to know whether
     * a re-render is worth triggering. Before the parser is loaded the bytes
     * are kept and `false` is returned; {@link subscribe} listeners are told
     * if they later fill in an outline that a lookup already asked for. Either
     * way, bytes that do not parse leave the font already registered for this
     * key (or still waiting for the parser) in place.
     */
    registerFontBytes(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean;
    /** Forget a file {@link registerFontBytes} took; true when it was the key's font (see the class note). */
    unregisterFontBytes(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean;
    /** Repaint: the page's faces changed, so traced glyphs differ (see the class note). */
    notifyFontsChanged(): void;
    private deckFont;
    /** Parse `bytes` for `key`; on failure the font already set for `key` stays. */
    private parseInto;
    private addPendingBytes;
    private hasPending;
    private dropPending;
    /**
     * Resolve the candidates waiting for `key` as if each had been parsed on
     * arrival (the parser must be loaded): the newest bytes that parse win, and
     * only when none do is the key's first trusted embedded font, the one an
     * eager registration would have parsed, decoded and parsed. Untrusted
     * embedded candidates are passed over without marking the key attempted.
     */
    private resolvePending;
    private resolveAllPending;
    /** Parse the waiting candidates of the keys lookups missed, the only ones a repaint needs. */
    private resolveMissed;
    private resolveMissedOrLoad;
    private loadParser;
    /** Coalesce notifications, and never call listeners from inside a caller's own update. */
    private notify;
    private requestParser;
}
//# sourceMappingURL=text-warp-outline-font-cache.d.ts.map