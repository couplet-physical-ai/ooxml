/**
 * What the code pane's Find bar does: open it on the selection, step through matches, replace one
 * or all. The edits go through the pane's `replace`, so they join its undo history.
 *
 * @module vba/editor/code-find-actions
 */
import type { VbaTranslate } from '../strings/index.js';
import { type CodeFindActions, type CodeFindState } from './code-find.js';
/** What the actions need from the pane. */
export interface CodeFindHost {
    readonly area: HTMLTextAreaElement | null;
    readonly code: string;
    readonly readOnly: boolean;
    readonly t: VbaTranslate;
    readonly renderRoot: HTMLElement | DocumentFragment;
    find: CodeFindState;
    /** Where the last selection started. */
    readonly anchor: number;
    /** Select `at`..`end` and scroll it into view. */
    select(at: number, end: number): void;
    replace(start: number, end: number, insert: string, select?: readonly [number, number]): void;
    focusCode(): void;
}
export declare class CodeFindController {
    private readonly host;
    constructor(host: CodeFindHost);
    open(replace: boolean): void;
    step(back: boolean): void;
    private selectMatch;
    private replaceOne;
    private replaceAll;
    /** The Find bar's callbacks. */
    get actions(): CodeFindActions;
}
