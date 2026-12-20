/**
 * The code pane's overlay: which lines are drawn (the visible ones and a margin either side) and
 * their templates (line numbers, highlighted segments, squiggles, find marks).
 *
 * @module vba/editor/code-lines
 */
import { type TemplateResult } from 'lit';
import type { VbaDiagnosticEntry, VbaHighlighter } from '../types.js';
import type { CodeFindState } from './code-find.js';
import { type WindowHighlighter } from './code-segments.js';
/** Pixel height of a code line; the stylesheet uses the same value. */
export declare const LINE_HEIGHT = 19;
/** Lines drawn above and below the visible ones, so short scrolls need no redraw. */
export declare const OVERSCAN = 40;
export interface CodeWindow {
    from: number;
    to: number;
}
/** The lines to draw for a scroll position and viewport height. */
export declare function visibleWindow(scrollTop: number, height: number, count: number): CodeWindow;
/** The columns drawn of a line longer than {@link LONG_LINE}: the visible ones and a margin. */
export interface ColumnWindow {
    from: number;
    to: number;
    /** Pixel width of one column (the font is monospaced). */
    width: number;
}
/** Columns to draw of a long line for a horizontal scroll position and viewport width. */
export declare function visibleColumns(scrollLeft: number, width: number, charWidth: number): ColumnWindow;
/** Columns a tab advances to the next multiple of; the stylesheet's `tab-size`. */
export declare const TAB_SIZE = 4;
/** The part of a long line to draw: code units `from`..`to`, starting at column `column`. */
export interface LineSlice {
    from: number;
    to: number;
    column: number;
}
/**
 * Which part of a line longer than {@link LONG_LINE} to draw for a column window, or null to draw
 * it whole. Where a code unit sits is its column only while every one before it is printable
 * ASCII (one column each) or a tab (to the next tab stop): a wide, combining or astral character
 * before the window makes the columns unknown, so such a line is drawn whole. The slice starts on
 * a tab stop, so the tabs drawn in it line up with the textarea's.
 */
export declare function lineSlice(text: string, columns: ColumnWindow): LineSlice | null;
/** Whether any line of the window is drawn by columns (longer than {@link LONG_LINE}). */
export declare function hasLongLine(lines: readonly string[], window: CodeWindow): boolean;
export interface CodeDebugLines {
    readonly points: ReadonlySet<number>;
    /** The lines whose breakpoint has a condition. */
    readonly conditions?: ReadonlySet<number>;
    readonly current: number;
    toggle?(line: number): void;
}
export interface RenderLinesInput {
    debugLines?: CodeDebugLines | null;
    lines: readonly string[];
    starts: readonly number[];
    window: CodeWindow;
    columns: ColumnWindow;
    tokens: WindowHighlighter;
    highlighter: VbaHighlighter | null;
    diagnostics: readonly VbaDiagnosticEntry[];
    find: CodeFindState;
}
/** The window's line-number and code templates. */
export declare function renderLines(input: RenderLinesInput): {
    numbers: TemplateResult[];
    lines: TemplateResult[];
};
