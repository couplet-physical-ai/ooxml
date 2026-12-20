/**
 * Per-run inline-style builder for rendered text runs (framework-agnostic).
 *
 * Maps a `TextSegment`'s `TextStyle` onto a neutral CSS record that every
 * binding applies to its own run span. React included: its `text-segment-render`
 * now starts from this record and re-resolves only the handful of properties it
 * derives more precisely (colour/size/family fallbacks, PANOSE substitution,
 * the `@baseline` percentage, the `@kern` threshold, per-run BiDi), each of
 * which is documented there as a gap in this module rather than a preference.
 * Split out of `text-paragraphs` to keep each module focused and small; this
 * module itself later split its letter-spacing/split helpers into
 * `text-run-spacing.ts`, its hollow-text fill decision into
 * `text-run-hollow.ts`, and its nested-decoration / underline-variant helpers
 * into `text-run-decoration.ts`, for the same reason.
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { RunFontSpec } from './text-metric-tracking.js';
/** A plain CSS style map (keys are CSS properties; binding-agnostic). */
export type RunStyle = Record<string, string | number>;
/** Apply the alpha retained in a resolved theme-colour reference to its text paint. */
export declare function textRunColor(color: string, alpha: number | undefined): string;
/** Super/subscript glyphs render at ~65% of the run font size (matches React). */
export declare const BASELINE_FONT_SCALE = 0.65;
/**
 * Resolve `a:rPr/@kern` to a CSS `font-kerning` keyword.
 *
 * OOXML `@kern` is a MINIMUM FONT SIZE (hundredths of a point) above which
 * kerning applies, not an on/off flag: `kern="1200"` means "kern this run
 * only if it renders at 12pt or larger". `0` disables kerning outright
 * regardless of size. Reducing it to a boolean (any non-zero value enables
 * kerning) was shared's own behaviour before this function existed - React's
 * `text-segment-render.tsx` already read the threshold correctly, so Vue,
 * Angular, Svelte and Vanilla (which render `run.style` from shared verbatim)
 * disagreed with React on any run below its authored threshold.
 *
 * @param kerning    `a:rPr/@kern`, in hundredths of a point (or `undefined`
 *                   when the run authors none, which leaves kerning unset).
 * @param fontSizePx The run's resolved font size in CSS px (already reflects
 *                   `a:normAutofit/@fontScale` and any super/sub shrink).
 * @returns `'normal'` / `'none'`, or `undefined` when the run authors no `@kern`.
 */
export declare function resolveFontKerning(kerning: number | undefined, fontSizePx: number | undefined): 'normal' | 'none' | undefined;
/**
 * Per-run inline style derived from a TextSegment's style.
 *
 * `fontScale` is the body's `a:normAutofit/@fontScale` (see
 * `resolveAutoFitFontScale`). It has to be applied HERE and not only on the
 * text body, because a run that authors its own `sz` overrides the body's
 * font-size, so scaling the body alone left every authored run at full size.
 *
 * `context` only feeds the metric measurement behind `letter-spacing`; the
 * emitted style still declares nothing the run did not author. It is optional:
 * without it the run is measured with its own text and against the default
 * font, which is what it renders with anyway when it inherits nothing.
 */
export interface RunStyleContext {
    /** What the run actually renders, if not `seg.text` (field substitution). */
    text?: string;
    /** What the run inherits from the text body when it declares no font. */
    blockFont?: RunFontSpec;
    /** The paragraph says `latinLnBrk="1"` (see the Korean rule below). */
    latinLineBreak?: boolean;
}
export declare function segmentStyleToCss(seg: TextSegment, fontScale?: number, context?: RunStyleContext): RunStyle;
/**
 * The font a run will actually paint with: its own declarations where it made
 * them, the text body's where it did not. Bold and italic are always the run's
 * own, because {@link segmentStyleToCss} declares both unconditionally.
 *
 * Exported so a caller that re-measures pieces of a run (see
 * `splitRunForMetrics`) resolves the font exactly the way the run style did,
 * rather than keeping a second copy of the fallback rules.
 */
export declare function resolveRunFont(style: RunStyle, s: NonNullable<TextSegment['style']>, blockFont?: RunFontSpec): RunFontSpec;
//# sourceMappingURL=text-run-style.d.ts.map