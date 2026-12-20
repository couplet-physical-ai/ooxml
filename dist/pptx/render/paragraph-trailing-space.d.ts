/**
 * Trailing spaces at the end of a right-aligned or centred paragraph.
 *
 * PowerPoint ignores a paragraph's trailing spaces when it aligns the line:
 * `"Right aligned trailing spaces      "` with `algn="r"` puts the `s` of
 * `spaces` on the right margin (COM-verified, audit-text slide 18). The text
 * block renders with `white-space: pre-wrap`, where Chromium keeps those
 * preserved spaces in the line it aligns, so the visible text sat a space
 * run's width short of the margin. Dropping them from the render model (the
 * document itself is untouched) gives PowerPoint's placement.
 *
 * @module paragraph-trailing-space
 */
/** The run fields this pass reads; anything with extras is left alone. */
export interface TrimmableRun {
    text: string;
    equation?: unknown;
    tabLines?: unknown;
    scriptRuns?: unknown;
    ruby?: unknown;
    underlineWordPieces?: unknown;
    /** A hanging punctuation mark's advance (`text-east-asian-breaks`), never trimmed. */
    hangingSpace?: boolean;
}
/**
 * Drop the paragraph-final whitespace from `runs` when the paragraph's
 * alignment would otherwise let it push the visible text off the margin.
 * Returns `runs` itself when nothing changes.
 */
export declare function trimParagraphTrailingSpaces<T extends TrimmableRun>(runs: T[], cssAlign: string | undefined, rtl: boolean): T[];
//# sourceMappingURL=paragraph-trailing-space.d.ts.map