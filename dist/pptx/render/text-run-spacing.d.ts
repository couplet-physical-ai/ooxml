/**
 * Per-run letter-spacing helpers: the authored `a:rPr/@spc` character spacing,
 * combining it with a measured metric-tracking correction, and splitting one
 * styled run into the per-word / per-gap pieces a line needs to wrap the way
 * PowerPoint wrapped it (and, separately, the way `a:rPr/@u="words"` needs it
 * underlined).
 *
 * Split out of `text-run-style` to keep that module focused and small.
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { RunFontSpec } from './text-metric-tracking.js';
import type { RunStyle } from './text-run-style.js';
/**
 * The authored `a:rPr/@spc` character spacing in CSS px (hundredths of a point).
 * The measured PowerPoint metric compensation layers on top of this, so callers
 * that re-derive a per-piece `letter-spacing` need the authored part on its own.
 */
export declare function authoredLetterSpacingPx(style: TextSegment['style']): number;
/** `letter-spacing` for a run piece: authored spacing plus its own tracking. */
export declare function pieceLetterSpacing(authoredPx: number, tracking: number): string | undefined;
/**
 * Remove the underline decoration (and the style/thickness/offset/colour CSS
 * that only describes an underline's own appearance) from a piece's style,
 * while preserving any OTHER decoration line it carries (`line-through`).
 *
 * D2-G3: `a:rPr/@u="words"` underlines only the non-whitespace characters of
 * a run, leaving inter-word spaces unmarked - distinct from `sng`'s continuous
 * line. Used on the whitespace pieces {@link splitStyledRun} produces for such
 * a run; a word piece keeps its style untouched.
 */
export declare function stripUnderlineDecoration(style: RunStyle): RunStyle;
/**
 * Split one styled run into the per-word / per-gap runs that make a LINE
 * measure what PowerPoint measured (see `splitRunForMetrics`), further split
 * at word/whitespace boundaries when the run is `a:rPr/@u="words"` so the
 * whitespace pieces render undecorated (D2-G3).
 *
 * Every binding that renders one span per run gets exact wrapping by emitting
 * these instead of the single run, so this is the one place the "which pieces,
 * what spacing" decision lives: shared's `buildParagraphs` covers Vue, Svelte
 * and Vanilla, Angular's own paragraph builder calls it directly, and React
 * splits inside its span.
 *
 * Returns a single entry (the run unchanged) when there is nothing to split,
 * which is the common case for short labels and one-word runs.
 *
 * @param underlineWords Whether the run's underline is `a:rPr/@u="words"`
 *   (checked by the caller against the segment's `underline`/`underlineStyle`).
 *   The metric-tracking boundary (whitespace vs. non-whitespace) already
 *   coincides with the underline-word boundary whenever a real measurer is
 *   available, but a piece can still straddle both when it is not (no
 *   `document`/canvas, e.g. a non-browser render), so this re-splits each
 *   metric piece with the independent, measurement-free
 *   {@link splitWordsForUnderline} rather than assuming the metric split
 *   already gives word/gap granularity.
 */
export declare function splitStyledRun(text: string, style: RunStyle, font: RunFontSpec, authoredPx: number, underlineWords?: boolean): Array<{
    text: string;
    style: RunStyle;
}>;
//# sourceMappingURL=text-run-spacing.d.ts.map