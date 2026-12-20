/**
 * Plain-text helpers of the code pane: line starts, offsets and positions, the logical line a
 * continuation (` _`) belongs to, indentation, and the procedure a line falls in. All DOM-free.
 *
 * @module vba/editor/code-text
 */
import type { VbaProcedureEntry } from '../types.js';
/** Offsets where each line starts; `\r\n` and `\n` both end a line. */
export declare function lineStarts(text: string): number[];
/** 0-based line of `offset` (binary search over `starts`). */
export declare function lineOf(starts: readonly number[], offset: number): number;
/** 1-based line and column of `offset`. */
export declare function positionOf(starts: readonly number[], offset: number): {
    line: number;
    column: number;
};
/** The offset of a 1-based line and column, clamped to the text. */
export declare function offsetOf(starts: readonly number[], text: string, line: number, column?: number): number;
/** The lines of `text` without their terminators (a trailing `\r` is dropped). */
export declare function splitLines(text: string): string[];
/** True when `line` ends in VBA's line continuation (a space or tab, then `_`). */
export declare function continues(line: string): boolean;
/** The first line of the logical line `index` belongs to (walks back over continuations). */
export declare function logicalStart(lines: readonly string[], index: number, limit?: number): number;
/** The leading spaces and tabs of `line`. */
export declare function indentOf(line: string): string;
/** The procedure the 1-based `line` falls in: the last one starting at or before it, or null. */
export declare function procedureAt(procedures: readonly VbaProcedureEntry[], line: number): VbaProcedureEntry | null;
/** The end (exclusive, within the line) of the word starting at `column` (0-based). */
export declare function wordEnd(line: string, column: number): number;
export interface FindOptions {
    matchCase: boolean;
    wholeWord: boolean;
}
/** Start offsets of `query` in `text`, at most `limit` of them. */
export declare function findAll(text: string, query: string, options: FindOptions, limit?: number): number[];
