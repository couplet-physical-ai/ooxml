/**
 * What the code pane draws for each visible line: the host's tokens for a window of lines
 * (highlighted on demand and cached per line, so a keystroke re-highlights a few dozen lines, not
 * the module) split with the squiggles and find marks into styled segments. Work per line is
 * bounded: a line longer than {@link LONG_LINE} is not sent to the highlighter (and `code-lines`
 * draws it only around the visible columns where it can), and tokens and marks per line are
 * capped. DOM-free.
 *
 * @module vba/editor/code-segments
 */
import type { VbaHighlighter, VbaTokenKind } from '../types.js';
/** A line longer than this is drawn plain, and only around the visible columns when they are known. */
export declare const LONG_LINE = 2000;
/** At most this many tokens are kept for one line. */
export declare const MAX_LINE_TOKENS = 2000;
/** At most this many marks (squiggles, find matches) are drawn on one line. */
export declare const MAX_LINE_MARKS = 500;
/** A token within one line: `start` and `end` are line offsets. */
export interface LineToken {
    kind: VbaTokenKind;
    start: number;
    end: number;
}
/** A styled range within one line (a squiggle, a find match). */
export interface LineMark {
    start: number;
    end: number;
    className: string;
}
/** A run of a line's text with the classes that style it. */
export interface Segment {
    text: string;
    className: string;
}
export declare class WindowHighlighter {
    private cache;
    /** Milliseconds the last highlighter call took (0 when the window came from the cache). */
    lastMs: number;
    /** How many lines the last highlighter call covered. */
    lastLines: number;
    /** Forget every cached line (a new highlighter or a new module). */
    reset(): void;
    /** Tokens of lines `from` to `to` (exclusive), highlighting the window when any line changed. */
    tokens(lines: readonly string[], from: number, to: number, highlight: VbaHighlighter | null): LineToken[][];
    private fill;
}
/**
 * Split columns `from` to `to` of `text` at every token and mark edge; each segment names its token
 * kind and marks. One sweep over the sorted edges: overlapping tokens keep the earlier one, and at
 * most {@link MAX_LINE_TOKENS} tokens and {@link MAX_LINE_MARKS} marks count.
 */
export declare function lineSegments(text: string, tokens: readonly LineToken[], marks: readonly LineMark[], from?: number, to?: number): Segment[];
