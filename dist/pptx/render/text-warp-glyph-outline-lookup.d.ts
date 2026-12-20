/**
 * Glyph-outline lookup over a {@link GlyphOutlineFontCache}: extracts one
 * glyph's outline commands from a parsed font file, and builds the
 * `getGlyphOutline` callback `buildGlyphEnvelopeBlock` accepts, falling back
 * to tracing the browser's own rendering when no font file is available.
 *
 * Kept apart from `text-warp-outline-font-cache.ts` (which owns parsing,
 * caching and the on-demand parser load) and re-exported from it, so callers
 * keep importing these from the cache module.
 */
import type { Font } from 'opentype.js';
import type { GlyphOutlineCommand } from './text-warp-glyph-outline.js';
import type { GlyphOutlineFontCache } from './text-warp-outline-font-cache.js';
/**
 * Extract one glyph's outline commands from `font`, positioned at `(x, y)`
 * (the glyph's own baseline origin, matching `EnvelopeGlyphPlacement.x`/`.y`)
 * and scaled to `fontSizePx`.
 *
 * Returns `[]` for whitespace (no visible outline; still a resolvable
 * result, distinct from "unobtainable") and `undefined` when `font` cannot
 * shape `char` at all, so the caller falls back to the affine transform.
 */
export declare function extractGlyphOutlineCommands(font: Font, char: string, x: number, y: number, fontSizePx: number): GlyphOutlineCommand[] | undefined;
/** A minimal font-spec shape, structurally compatible with `EnvelopeFontSpec`. */
export interface GlyphOutlineCacheFontSpec {
    fontFamily?: string;
    fontSizePx?: number;
    bold?: boolean;
    italic?: boolean;
}
/**
 * Build the `getGlyphOutline` callback `buildGlyphEnvelopeBlock` (in
 * `text-warp-envelope-layout.ts`) accepts: looks up `cache` for the segment's
 * resolved font and, if found, extracts that glyph's outline from the font
 * file; otherwise traces the browser's own rendering of the glyph (see
 * `text-warp-glyph-trace.ts`). `undefined` only without a DOM canvas.
 */
export declare function createGlyphOutlineLookup(cache: GlyphOutlineFontCache): (char: string, font: GlyphOutlineCacheFontSpec, x: number, y: number) => GlyphOutlineCommand[] | undefined;
//# sourceMappingURL=text-warp-glyph-outline-lookup.d.ts.map