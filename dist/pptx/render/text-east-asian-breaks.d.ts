/**
 * East Asian line breaking the browser cannot be asked for in CSS: PowerPoint's
 * hanging punctuation (`a:pPr/@hangingPunct`) and its kinsoku switch
 * (`a:pPr/@eaLnBrk`).
 *
 * Ground truth (PowerPoint COM, Slide.Export of 20pt Yu Gothic paragraphs in
 * boxes a fraction of an em too narrow for the next character):
 *
 *  - `hangingPunct="1"` keeps an overflowing `、` `。` `，` `．` on the line,
 *    drawn past the right margin. NOTHING else hangs: closing brackets
 *    (`）` `」` `』` `】` `〉` `》`), `！` `？` `：` `・`, the prolonged-sound
 *    mark and small kana all wrap exactly as with `hangingPunct="0"`, pulling
 *    the preceding character down with them.
 *  - A hanging mark directly followed by a closing bracket (`。」`, `、）`,
 *    `、」』`) does NOT hang while kinsoku is on: the bracket may not start a
 *    line, so PowerPoint wraps the mark, the bracket AND the character before
 *    them together (`え。」` starts line 2). With `eaLnBrk="0"` the mark hangs
 *    and the bracket starts line 2 on its own.
 *  - `eaLnBrk="0"` switches the kinsoku rules off: a line may then start with
 *    `」`, `。`, `、` or a small kana, i.e. East Asian text breaks between any
 *    two characters. Latin words still break only between words.
 *  - Korean is the exception (PowerPoint for Mac, `lang="ko-KR"` runs): Hangul
 *    wraps at the spaces between words, like Latin, whether `eaLnBrk` is on
 *    or off. A Korean run therefore gets no break opportunity next to a Hangul
 *    character here (see {@link eastAsianBreaksForRun}), and `word-break:
 *    keep-all` on its span (`segmentStyleToCss`) for the browser's own breaks.
 *    With `latinLnBrk="1"` PowerPoint breaks Hangul anywhere again (a Latin
 *    word in the run still moves down whole before it splits), so a Korean
 *    run there gets `word-break: normal` and keeps these break opportunities.
 *  - None of this depends on run boundaries: a break between two differently
 *    formatted runs (`あいうえ` + a red `」たち`) follows exactly the same
 *    rules as inside one run. Callers therefore pass the character that
 *    FOLLOWS the text (`next`), taken from the next run.
 *
 * Only Safari implements CSS `hanging-punctuation`, and CSS `line-break:
 * anywhere` / `word-break: break-all` also split Latin words, so both are done
 * in the run text instead, as pieces every binding already renders:
 *
 *  - A hanging character becomes a zero-inline-size `inline-block` (so the
 *    line breaker never counts it), glued to the character before it with a
 *    WORD JOINER (so it cannot be pushed to the next line on its own), and
 *    followed by an ordinary space whose `word-spacing` makes it exactly the
 *    punctuation's own advance. Mid-line that space restores the advance, so
 *    nothing moves; at a line end it is trailing white space, which CSS hangs
 *    or collapses, so the punctuation paints past the margin, as in PowerPoint.
 *    (A negative margin does not work: Chromium decides a break before
 *    applying an inline's end margin.)
 *  - With kinsoku off, a ZERO WIDTH SPACE between two East Asian characters
 *    is a break opportunity no kinsoku rule can veto (UAX #14 LB8 outranks the
 *    "no break before closing punctuation" rules).
 *
 * @module text-east-asian-breaks
 */
import type { RunFontSpec } from './text-metric-tracking.js';
import type { RunStyle } from './text-run-style.js';
/** Which of the two behaviours a paragraph asks for. */
export interface EastAsianBreakOptions {
    /** `a:pPr/@hangingPunct="1"`. */
    hangingPunctuation: boolean;
    /** `a:pPr/@eaLnBrk="0"`: break between any two East Asian characters. */
    breakAnywhere: boolean;
    /** The run is Korean: Hangul breaks only between words (see the module doc). */
    keepHangulWords?: boolean;
    /** `a:pPr/@latinLnBrk="1"`: Hangul may break anywhere, so Korean words are not kept. */
    latinLineBreak?: boolean;
}
/** One piece of a run after the East Asian pass. */
export interface EastAsianPiece {
    text: string;
    /** Characters of the SOURCE text this piece stands for (inserted ones excluded). */
    sourceLength: number;
    /** Style to lay over the run's own; absent for plain text. */
    style?: RunStyle;
    /**
     * The space after a hanging character. It must survive the trailing-space
     * trim (`paragraph-trailing-space`): it IS the character's advance.
     */
    hangingSpace?: true;
}
/** Resolve a paragraph's flags; `undefined` when neither behaviour applies. */
export declare function resolveEastAsianBreakOptions(props: {
    hangingPunctuation?: boolean;
    eaLineBreak?: boolean;
    latinLineBreak?: boolean;
}): EastAsianBreakOptions | undefined;
/** Whether a run language (`a:rPr/@lang`) is Korean: `ko`, `ko-KR`. */
export declare function isKoreanLanguage(language: string | undefined): boolean;
/**
 * A paragraph's East Asian break options as they apply to one run: the same
 * object, or a copy that keeps Hangul words whole when the run is Korean.
 */
export declare function eastAsianBreaksForRun(options: EastAsianBreakOptions | undefined, language: string | undefined): EastAsianBreakOptions | undefined;
/** Whether `ch` is an East Asian (CJK / kana / hangul / fullwidth) character. */
export declare function isEastAsianChar(ch: string): boolean;
/**
 * Split `text` into the pieces that realise `options` (see the module doc).
 * Returns the text as one plain piece when nothing applies, which is every
 * run without East Asian punctuation or with both behaviours off.
 *
 * @param next The character right after `text` in the paragraph (the next
 *             run's first character), so a break at the run boundary follows
 *             the same rules as one inside the run. Omit at a paragraph end.
 */
export declare function splitEastAsianBreaks(text: string, options: EastAsianBreakOptions | undefined, font: RunFontSpec, next?: string): EastAsianPiece[];
/**
 * {@link splitEastAsianBreaks} over a run already split into styled pieces
 * (`splitStyledRun`): each piece's own style carries over, with a hanging
 * piece's extra layout merged on top. The input comes back untouched when
 * `options` is absent. `next` is the character after the whole run (see
 * {@link splitEastAsianBreaks}); each piece looks ahead into the one after it.
 */
export declare function splitEastAsianRunPieces(pieces: ReadonlyArray<{
    text: string;
    style: RunStyle;
}>, options: EastAsianBreakOptions | undefined, font: RunFontSpec, next?: string): Array<{
    text: string;
    style: RunStyle;
    sourceLength: number;
    hangingSpace?: true;
}>;
/**
 * What follows piece `i` of a sequence of consecutive texts (a run's pieces,
 * or a paragraph's runs): the next non-empty piece's text, or `next`
 * (whatever follows the whole sequence) after the last one. An inline
 * equation in between is its own box, so nothing reaches across it.
 */
export declare function followingText(pieces: ReadonlyArray<{
    text: string;
    equation?: unknown;
}>, i: number, next?: string): string | undefined;
//# sourceMappingURL=text-east-asian-breaks.d.ts.map