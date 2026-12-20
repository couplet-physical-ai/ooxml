/**
 * CSS-ready tab layout for one run's text, built on the pure positioning maths
 * in `text-tab-layout.ts`.
 *
 * `buildRunTabLines` is the "pure decision function" every binding maps
 * mechanically onto its own template: it splits a run's text on `\n`, lays out
 * each line's `\t`-separated pieces against the paragraph's tab stops, and
 * returns, per piece, CSS a binding spreads verbatim onto a nested span (plus
 * a ready-filled leader string for the gap before it). A binding renders
 * nothing but `pieces.map(...)`; the alignment/leader decision itself never
 * has to be reimplemented per framework.
 */
import type { RunStyle } from './text-run-style.js';
import type { ScriptFontPiece } from './text-script-fonts.js';
import type { TabRenderContext } from './text-tab-layout.js';
/** One tabbed-line piece, ready to spread onto a binding's own span element. */
export interface TabbedRunPiece {
    text: string;
    /**
     * CSS for the span that wraps `text`: inline-block layout, this run's own
     * decoration repeated, and this piece's own PowerPoint advance-width
     * correction as `letter-spacing` (see `buildTabbedLine`). The piece is
     * nested inside the run's own span, and neither property inherits the way a
     * caller would want: `text-decoration-*` does not inherit into a nested
     * element at all (an ancestor's underline is drawn *through* its
     * descendants, but each descendant still computes `none` of its own), so a
     * caller passes the run's decoration subset (`nestedTextDecorationStyle`) to
     * have it repeated here; `letter-spacing` DOES inherit, which is exactly why
     * this piece sets it explicitly rather than only when non-zero - the run's
     * container span carries its own (wrong, whole-text) correction that would
     * otherwise leak in.
     */
    style: RunStyle;
    /** CSS for the leader-fill span preceding this piece, or `undefined` when there is no gap to fill. */
    leaderStyle?: RunStyle;
    /** Leader glyphs sized to fill `leaderStyle`'s width. Present only alongside `leaderStyle`. */
    leaderText?: string;
    /**
     * `a:rPr/@u="words"` per-word/gap sub-pieces of THIS tab piece's own text
     * (see `splitWordsForUnderline`), present only when the run's underline is
     * `words`. A tab-separated piece is otherwise rendered as a single span
     * (`text` + `style`), which underlines it continuously - correct for a
     * one-word piece, but wrong for a piece like `"Hello World"` between two tab
     * stops, which needs a gap under the space. A binding renders one SIBLING
     * span per entry IN PLACE OF the piece's single `text` span: each entry's
     * `style` is the piece's own `style` (the same inline-block layout and
     * advance-width correction, so the line measures exactly as before), with
     * the underline stripped on a gap entry. They must be siblings, not spans
     * nested inside the piece span: an ancestor's underline is drawn through
     * every inline descendant, so a nested gap could not lose it. `text`/`style`
     * stay the continuous-underline fallback for a binding that does not
     * render this field.
     */
    words?: Array<{
        text: string;
        style: RunStyle;
        caps?: ScriptFontPiece[];
    }>;
    /**
     * A small-caps run's piece (`a:rPr/@cap="small"`): its text as nested pieces, the lowercase
     * ones as capitals at PowerPoint's size (`nestSmallCaps`). A binding renders these inside the
     * piece span (or a `words` entry's span, which carries its own) in place of `text`.
     */
    caps?: ScriptFontPiece[];
}
/** One `\n`-split line of a run's tabbed text. */
export interface TabbedLineRun {
    pieces: TabbedRunPiece[];
}
/**
 * Build the per-line tabbed layout for a whole run's text.
 *
 * A run is laid out on its own (the tab stop's cursor starts at the run's own
 * left edge): this matches PowerPoint for the common case a tab-containing run
 * is authored as one run per line (a TOC "label \t page" row), which is what
 * every reported case of this bug looked like. A run whose line is split
 * across several *sibling* runs (different styles before/after the tab) is a
 * rarer authoring pattern this does not attempt to solve, matching the scope
 * of the React implementation this was extracted from.
 *
 * @param text             The run's rendered text (post field-substitution).
 * @param ctx              Parsed tab stops + the run's measurement font.
 * @param nestedDecoration This run's decoration subset, repeated onto every
 *                         piece span (see {@link TabbedRunPiece.style}).
 * @param measure           Injectable width function; defaults to a real
 *                          canvas measurement in `ctx.font`.
 * @param underlineWords    `a:rPr/@u="words"`: split each piece's text into
 *                          per-word/gap sub-pieces (see
 *                          {@link TabbedRunPiece.words}) instead of leaving it
 *                          continuously underlined.
 */
export declare function buildRunTabLines(text: string, ctx: TabRenderContext, nestedDecoration?: RunStyle, measure?: (text: string) => number, underlineWords?: boolean): TabbedLineRun[];
//# sourceMappingURL=text-tab-run-build.d.ts.map