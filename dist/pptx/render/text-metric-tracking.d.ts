/**
 * Per-run advance-width compensation, so the browser breaks lines where
 * PowerPoint breaks them.
 *
 * PowerPoint lays text out with GDI-compatible (hinted) metrics: every glyph
 * advance is snapped to a whole device pixel at 576 DPI, i.e. to 1/8 point,
 * i.e. to 1/6 of a CSS px. The browser uses unrounded fractional advances. The
 * two therefore disagree by up to 1/12 px per glyph, in EITHER direction, and
 * the accumulated disagreement over a line is what decides a knife-edge wrap.
 *
 * Ground truth (PowerPoint COM `TextRange.BoundWidth` over the issue #131 /
 * #149 deck): summing `round(advance * 6) / 6` reproduced all 78 advance-exact
 * measured lines to under 0.001 px, while the browser's own measurement of the
 * same strings ran anywhere from 1.07% narrow to 0.28% wide.
 *
 * That spread is the point. The first attempt at this (issue #131) applied a
 * flat 0.003em to every run, which is roughly the middle of the range: it
 * tipped genuinely-late wraps the right way but pushed every string the browser
 * already measured WIDER than PowerPoint over its column, so short labels that
 * PowerPoint keeps on one line ("Explore solution", "Secure Data Movement")
 * started wrapping (issue #149). No single constant can do this job; the
 * correction has to be derived from the actual characters.
 *
 * So: measure the run, compute the width PowerPoint would have measured, and
 * emit the letter-spacing that closes the gap. Two details decide whether that
 * works or does damage, and both are documented where they are made -
 * `advancesOf` (advances come from prefix differences, never from measuring a
 * character alone) and the clamp in `resolveMetricTrackingPx`.
 *
 * Measured end to end in Chromium, rendered span against COM ground truth: mean
 * error 0.026 px, worst 0.40 px, against 0.53 px / 2.05 px uncompensated. On
 * shaped scripts the correction moves the text by 0.00% (Arabic, CJK) to 0.08%
 * (Devanagari), i.e. nothing visible.
 */
/** The font a run actually renders with, after substitution and autofit. */
export interface RunFontSpec {
    /** Resolved CSS `font-family` list (already PANOSE-substituted). */
    fontFamily?: string;
    /** Resolved CSS font size in px (already scaled by `normAutofit`). */
    fontSizePx?: number;
    bold?: boolean;
    italic?: boolean;
    /** Drawn in capitals (`text-transform: uppercase`): measured as the capitals it paints. */
    caps?: boolean;
}
/**
 * The letter-spacing (in CSS px) that makes `text` render at the width
 * PowerPoint measured it at. `0` when there is nothing to correct, no DOM to
 * measure with, or the correction came out implausible.
 *
 * The divisor is the character count, not the gap count: every engine adds the
 * spacing after the final character too, and that trailing gap is part of the
 * inline box the line breaker sees. Being wrong about that convention would
 * cost one unit of tracking (~0.04 px), well inside the tolerance here.
 *
 * The result is clamped to half a grid step per character, and that bound is
 * the model's own definition rather than a magic number: snapping an advance to
 * the grid can move it by at most half a step, so a correction larger than that
 * is not describing rounding at all. It means the browser and PowerPoint
 * disagree for some other reason - kerning the run enables and PowerPoint does
 * not, a font that never loaded - and uniform letter-spacing is the wrong tool
 * for those. Clamping keeps the correction imperceptible (at most 0.083 px per
 * glyph) instead of visibly stretching the text to chase a difference it cannot
 * legitimately close.
 */
export declare function resolveMetricTrackingPx(source: string, font: RunFontSpec): number;
/** A stretch of a run that carries its own tracking. */
export interface MetricRunPiece {
    text: string;
    /** letter-spacing in CSS px that renders `text` at PowerPoint's width. */
    tracking: number;
}
/**
 * Cut a run at every line-break opportunity so each piece can carry its own
 * tracking.
 *
 * One tracking for a whole run makes the RUN measure exactly, but a line is a
 * prefix of it, and the rounding error is not spread evenly through the text -
 * so a line can still come out up to ~0.95 px off, which is enough to move a
 * break (issue #149, slide 5: "operational" fitted on a line PowerPoint had
 * already closed). Give every word its own tracking and every whitespace gap
 * its own, and any line the browser assembles out of whole pieces measures
 * exactly what PowerPoint measured, because advances simply add up.
 *
 * A break INSIDE a piece (mid-word, or between CJK characters, which have no
 * spaces to cut at) falls back to that piece's average - i.e. to the run-level
 * behaviour, never worse.
 *
 * Returns a single piece when the run has no interior boundary, which keeps the
 * common case (a short label, a one-word run) at exactly one span.
 */
export declare function splitRunForMetrics(text: string, font: RunFontSpec): MetricRunPiece[];
/**
 * {@link resolveMetricTrackingPx} as a CSS length, or `undefined` when the run
 * needs no correction (so callers can leave `letter-spacing` undeclared rather
 * than emitting a no-op `0px`).
 */
export declare function resolveMetricTracking(text: string, font: RunFontSpec): string | undefined;
/**
 * The width `text` actually PAINTS at once {@link resolveMetricTrackingPx}'s
 * correction is applied as `letter-spacing` (browser measurement plus the
 * tracking added once per character, same formula as {@link splitStyledRun}
 * in `text-run-spacing.ts`).
 *
 * Exported for `text-tab-run-build.ts`: a tabbed piece is positioned by the
 * leader gap laid out in front of it rather than by absolute CSS, so unlike an
 * ordinary run its LAYOUT and its PAINT have to agree on one width or the next
 * tab stop drifts once the correction is actually applied.
 *
 * @param naturalWidth The caller's own (unhinted) measurement of `text`, so
 *   this does not measure the same string on the canvas twice.
 */
export declare function resolveTrackedTextWidth(text: string, font: RunFontSpec, naturalWidth: number): number;
/** Test hook: forget every measurement (also used by the font-load listener). */
export declare function resetMetricTrackingCache(): void;
/**
 * The kerning (px) the font draws the pair `left` + `right` with in `font`: what a browser leaves
 * out where the two letters are in different elements (a small-caps run's parts).
 */
export declare function resolvePairKerningPx(left: string, right: string, font: RunFontSpec): number;
/** The ascent (px) of the box `font` draws an element's text in (its font's ascent). */
export declare function resolveFontAscentPx(font: RunFontSpec): number;
//# sourceMappingURL=text-metric-tracking.d.ts.map