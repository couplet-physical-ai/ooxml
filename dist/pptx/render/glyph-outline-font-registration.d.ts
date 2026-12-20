/**
 * Document lifetime of the embedded fonts a `GlyphOutlineFontCache` holds
 * before they are needed (see `text-warp-outline-font-cache.ts`).
 *
 * The cache only records a deck's embedded fonts when they are registered and
 * decodes one when its `(family, bold, italic)` is first looked up. A deck
 * without envelope WordArt never looks any up, so without a release every
 * recorded font, with its original bytes and the deck's whole font list,
 * would stay in the cache for as long as the cache lives (each binding keeps
 * one module-wide cache). This module holds those records per document:
 *
 *  - {@link EmbeddedFontCandidates} keeps the records per key, in registration
 *    order, and removes one document's records when its last owner releases
 *    it. Registering a list that is already registered adds an owner but no
 *    records, so two viewers showing the same list share them.
 *  - {@link createEmbeddedOutlineFontsSlot} is what a viewer holds: it tracks
 *    the deck it currently shows, releases the previous deck when another
 *    one is set, and releases the current one when the viewer goes away.
 *
 * A document is identified by its font list (`PptxEmbeddedFont[]` from one
 * load), which is also what the trust check is memoised on.
 *
 * @module render/glyph-outline-font-registration
 */
import type { PptxEmbeddedFont } from 'ooxml-core/pptx';
/** An embedded variant recorded for a key, with the list it came from. */
export interface EmbeddedFontCandidate {
    font: PptxEmbeddedFont;
    list: readonly PptxEmbeddedFont[];
}
/** Releases one document's embedded fonts from the cache it was registered with. */
export type ReleaseEmbeddedFonts = () => void;
/**
 * Embedded font candidates per cache key, grouped by the document (font list)
 * that registered them.
 */
export declare class EmbeddedFontCandidates {
    private readonly byKey;
    /** Weak, so a list that is no longer referenced by any candidate is not kept here. */
    private readonly registrations;
    /**
     * Record each font of `list` under `keyOf(font)`, after the candidates
     * already recorded for that key. `keyOf` returns `undefined` for a font
     * that needs no record. A list that is already registered is left as it is,
     * so its fonts keep their place, and gains one more owner. Returns this
     * owner's release: the candidates `list` has here are removed once every
     * owner has released. Calling a release again does nothing, and a release
     * from before the list was fully released never touches a later
     * registration of the same list.
     */
    add(list: readonly PptxEmbeddedFont[], keyOf: (font: PptxEmbeddedFont) => string | undefined): ReleaseEmbeddedFonts;
    /** Whether any candidate is recorded for `key`. */
    has(key: string): boolean;
    /** The keys that have candidates recorded. */
    keys(): IterableIterator<string>;
    /** Remove and return the candidates recorded for `key`, in registration order. */
    take(key: string): EmbeddedFontCandidate[] | undefined;
    /** Every candidate still recorded, key by key in registration order. */
    [Symbol.iterator](): IterableIterator<EmbeddedFontCandidate>;
    private release;
}
/** What {@link createEmbeddedOutlineFontsSlot} needs from a `GlyphOutlineFontCache`. */
export interface EmbeddedOutlineFontsRegistrar {
    registerEmbeddedFonts(fonts: readonly PptxEmbeddedFont[]): ReleaseEmbeddedFonts;
}
/** One viewer's registration of the deck it shows (see {@link createEmbeddedOutlineFontsSlot}). */
export interface EmbeddedOutlineFontsSlot {
    /**
     * Register `fonts` as the viewer's current deck. Setting another list
     * releases the previous one first; setting the current list again does
     * nothing. `null`, `undefined` and an empty list just release.
     */
    set(fonts: readonly PptxEmbeddedFont[] | null | undefined): void;
    /** Release the current deck, when the viewer is destroyed. Safe to call repeatedly. */
    release(): void;
}
/**
 * The embedded-font registration a viewer keeps with `cache` for the deck it
 * shows: call `set` when a deck is loaded (or its font list is replaced) and
 * `release` when the viewer is torn down.
 */
export declare function createEmbeddedOutlineFontsSlot(cache: EmbeddedOutlineFontsRegistrar): EmbeddedOutlineFontsSlot;
//# sourceMappingURL=glyph-outline-font-registration.d.ts.map