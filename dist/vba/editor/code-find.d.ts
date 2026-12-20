/**
 * Find and Replace within the module the code pane shows: the state (query, options, matches,
 * the current match) and the bar's template. The pane applies the edits it returns, so they go
 * through its undo history.
 *
 * @module vba/editor/code-find
 */
import { nothing } from 'lit';
import type { VbaTranslate } from '../strings/index.js';
export interface CodeFindState {
    open: boolean;
    replace: boolean;
    query: string;
    replacement: string;
    matchCase: boolean;
    wholeWord: boolean;
    /** Start offsets of the matches in the pane's text. */
    matches: readonly number[];
    /** Index into `matches` of the selected match, or -1. */
    current: number;
    /** What the status announces after a Replace All (`3 replaced`), until the query changes. */
    note: string;
}
export declare const closedFind: CodeFindState;
/** The state with its matches recomputed for `text`, keeping the current match near `caret`. */
export declare function refind(state: CodeFindState, text: string, caret: number): CodeFindState;
/**
 * Replace All as one edit, from the first match to the end of the last: every match counts, not
 * only the ones the pane highlights (those are capped).
 */
export declare function replaceAllEdit(text: string, state: CodeFindState): {
    at: number;
    removed: string;
    inserted: string;
    count: number;
} | null;
/** The match after (or before) `caret`, wrapping around. */
export declare function step(state: CodeFindState, caret: number, back: boolean): CodeFindState;
/** The status line: `2 of 5`, `No matches`, or the Replace All note. */
export declare function findStatus(state: CodeFindState, t: VbaTranslate): string;
export interface CodeFindActions {
    change(next: Partial<CodeFindState>): void;
    step(back: boolean): void;
    replaceOne(): void;
    replaceAll(): void;
    close(): void;
}
export declare function renderFind(state: CodeFindState, t: VbaTranslate, readOnly: boolean, actions: CodeFindActions): typeof nothing | import("lit").TemplateResult<1>;
