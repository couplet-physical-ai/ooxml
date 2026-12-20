/**
 * Keys and byte helpers of the WordArt glyph-outline font cache
 * (`text-warp-outline-font-cache.ts`), kept apart so the cache module holds only its state.
 *
 * @module render/text-warp-outline-font-keys
 */
/**
 * The bytes as a real `ArrayBuffer`, which `opentype.parse` wants; `bytes` may be a view over a
 * larger buffer (e.g. `rawFontData` sliced from a ZIP entry), so this copies only the bytes this
 * font actually owns.
 */
export declare function toArrayBuffer(bytes: Uint8Array): ArrayBuffer;
/**
 * The primary family name out of a CSS `font-family` VALUE, which may be a
 * comma-separated fallback list with quoted entries (e.g.
 * `'"Calibri", "Carlito", sans-serif'`, what `getSubstituteFontFamily` in
 * `ooxml-core/pptx` returns and every binding's segment-font resolver
 * passes through the cache) - a plain, single family name (what
 * `PptxEmbeddedFont.name` and `collectReferencedFontFamilies` already
 * produce) passes through unchanged.
 */
export declare function primaryFontFamily(family: string): string;
/** Whether two font files hold the same bytes (the same view is the fast case). */
export declare function sameBytes(a: Uint8Array | undefined, b: Uint8Array): boolean;
/** The cache key of a `(family, bold, italic)` variant. */
export declare function cacheKey(family: string, bold: boolean, italic: boolean): string;
//# sourceMappingURL=text-warp-outline-font-keys.d.ts.map