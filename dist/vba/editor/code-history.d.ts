/**
 * The code pane's undo history: each edit is a replacement (offset, removed text, inserted text)
 * with the selection before and after it. Typing runs merge into one step, like an editor's undo;
 * the depth is bounded. DOM-free.
 *
 * @module vba/editor/code-history
 */
export interface CodeEdit {
    at: number;
    removed: string;
    inserted: string;
    /** Selection before the edit. */
    before: readonly [number, number];
    /** Selection after the edit. */
    after: readonly [number, number];
}
/** The edit that turns `previous` into `next`: their common prefix and suffix left out. */
export declare function diffText(previous: string, next: string, before: readonly [number, number], after: readonly [number, number]): CodeEdit | null;
/** Apply `edit` (or its inverse) to `text`. */
export declare function applyEdit(text: string, edit: CodeEdit, inverse?: boolean): string;
export declare class CodeHistory {
    private readonly depth;
    private readonly now;
    private readonly done;
    private readonly undone;
    private lastTime;
    private sealed;
    constructor(depth?: number, now?: () => number);
    get canUndo(): boolean;
    get canRedo(): boolean;
    /** Record an edit; `typing` lets it merge with the typing run before it. */
    push(edit: CodeEdit, typing?: boolean): void;
    /** End the current typing run (the caret moved, the pane lost focus). */
    seal(): void;
    /** The edit to reverse, moved to the redo stack. */
    undo(): CodeEdit | null;
    /** The edit to reapply, moved back to the undo stack. */
    redo(): CodeEdit | null;
    clear(): void;
}
