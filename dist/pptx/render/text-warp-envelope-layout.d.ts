import { measureGlyphAdvances, resetGlyphEnvelopeMeasureCache } from './text-warp-envelope-measure.js';
import type { EnvelopeAlign, EnvelopeGlyphPlacement, EnvelopeSegmentInput, GlyphOutlineLookup } from './text-warp-envelope-types.js';
import type { EnvelopeTextBody } from './text-warp-envelope-wrap.js';
export type { EnvelopeAlign, EnvelopeFontSpec, EnvelopeGlyphPlacement, EnvelopeSegmentInput, GlyphOutlineLookup, GlyphOutlineLookupFont, } from './text-warp-envelope-types.js';
export { measureGlyphAdvances, resetGlyphEnvelopeMeasureCache };
/**
 * Build every paragraph's glyph placements for one envelope-warped text
 * block in a `width` x `height` shape box. Returns one array per paragraph
 * (in order), each empty when the preset is outside the envelope family, the
 * box is degenerate, or the block has no ink at all. A paragraph that wraps
 * still returns one array, holding all of its rows' glyphs.
 *
 * `textBody` is the element's text style (its `a:bodyPr` insets and `wrap`):
 * with it, paragraphs wrap at `width` less the insets before the warp, unless
 * it says `wrap="none"`. Without it nothing wraps.
 */
export declare function buildGlyphEnvelopeBlock(preset: string, paragraphs: EnvelopeSegmentInput[][], width: number, height: number, align: EnvelopeAlign, adj?: number, adj2?: number, getGlyphOutline?: GlyphOutlineLookup, textBody?: EnvelopeTextBody): EnvelopeGlyphPlacement[][];
/**
 * Single-paragraph convenience wrapper around {@link buildGlyphEnvelopeBlock}:
 * the placements for a block that consists of `segments` alone.
 */
export declare function buildGlyphEnvelope(preset: string, segments: EnvelopeSegmentInput[], width: number, height: number, align: EnvelopeAlign, adj?: number, adj2?: number, getGlyphOutline?: GlyphOutlineLookup, textBody?: EnvelopeTextBody): EnvelopeGlyphPlacement[];
//# sourceMappingURL=text-warp-envelope-layout.d.ts.map