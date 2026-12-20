/**
 * The code pane's editing: its text buffer and undo history, and how an edit reaches both and the
 * textarea. Every edit (typing, a pane command, undo, redo) writes only the changed range into the
 * textarea and updates only the changed lines of the buffer.
 *
 * @module vba/editor/code-session
 */
import { CodeBuffer } from './code-buffer.js';
import { CodeHistory } from './code-history.js';
/** The code pane's change event: `{ source }` after each edit. */
export declare const VBA_CODE_CHANGE_EVENT = "office-vba-code-change";
/** Timings of the last edit, for performance checks: what a keystroke cost. */
export interface VbaCodePaneMetrics {
    /** Milliseconds from the input event to the redrawn lines. */
    inputMs: number;
    /** Milliseconds the host highlighter took for the last window (0 when cached). */
    highlightMs: number;
    /** Lines the last highlighter call covered. */
    highlightLines: number;
}
/** What the session needs from the pane. */
export interface CodeSessionHost {
    readonly area: HTMLTextAreaElement | null;
    readonly readOnly: boolean;
    /** Called after every edit. */
    changed(history?: CodeHistoryStep): void;
}
export interface CodeHistoryStep {
    readonly token: object;
    readonly undo: boolean;
}
/** Whether `text` is one character (code point): a typed letter, or an emoji typed as one. */
export declare function oneCharacter(text: string): boolean;
export declare class CodeSession {
    private readonly host;
    readonly buffer: CodeBuffer;
    readonly history: CodeHistory;
    private readonly tokens;
    private composing;
    constructor(host: CodeSessionHost);
    /** A new text: no history and no composition in progress. */
    reset(): void;
    /** Replace `start`..`end` with `insert` as one undo step and select `select` after it. */
    replace(start: number, end: number, insert: string, select?: readonly [number, number]): void;
    private changed;
    undo(): void;
    redo(): void;
    private travel;
    /** Apply an edit to the textarea (only the changed range) and to the buffer. */
    private write;
    /**
     * The textarea's own input (typing, paste, cut, drop) from the selection `before`: one undo
     * step, found near the caret. While a composition runs its stages only update the buffer; the
     * composition becomes one step when it ends. False when nothing changed.
     */
    input(event: InputEvent, before: readonly [number, number]): boolean;
    /**
     * A composition starts or ends. Its stages (k, ka, kan, then the committed text) are one undo
     * step from the selection it started at, so undo never leaves a stage that was not committed.
     */
    compose(event: CompositionEvent, before: readonly [number, number]): void;
    /** Bring the buffer up to the textarea's text; the edit, or null when nothing changed. */
    private take;
}
