import { type TextReplacementOptions } from 'ooxml-core/text';
import type { ViewerController, ViewerState } from './controller.js';
import type { TextEditOutcome } from './text-edit-outcome.js';
/**
 * Visio's in-place text editing: double-click a shape, press F2 or start typing with one shape
 * selected, and its text becomes editable where it is drawn. Esc, clicking elsewhere on the canvas
 * or selecting something else saves the change as one undoable edit (as in Visio, Esc keeps what
 * you typed); Enter starts a new line. Ribbon commands leave the editor open, and the draft
 * survives other edits to the same drawing. The editor is a plain textarea (`#edit-text`), so
 * Insert Symbol, Field and Spelling work on it.
 */
export declare class ViewerInlineText {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly announce;
    readonly input: HTMLTextAreaElement;
    constructor(viewport: HTMLElement, controller: ViewerController, announce: (message: string) => void);
    /** The browser's spell checker underlines mistakes while editing (Options > Proofing). */
    set spellcheck(value: boolean);
    /** Whether the editor grows with text taller than the shape (Options > Advanced). */
    autoSize: boolean;
    autoCorrect: TextReplacementOptions;
    /**
     * Told where the text selection is (viewport pixels, top centre of the editor) when it is
     * non-empty, or `undefined` when it collapses: the Mini Toolbar follows it.
     */
    onSelection: ((at: {
        x: number;
        y: number;
    } | undefined) => void) | undefined;
    get editing(): boolean;
    wire(): () => void;
    /**
     * Start editing the one selected shape's text. `typed` replaces the text with a typed character,
     * as typing on a selected shape does in Visio. False when the selection has no editable text.
     */
    start(typed?: string): boolean;
    /** Save the draft as one edit; `focusCanvas` returns keyboard focus to the drawing. */
    commit(focusCanvas: boolean): Promise<void>;
    /**
     * Save the draft and resolve once its edit completed. A commit already in flight (a blur, Esc
     * or tool change got there first) is awaited rather than repeated; with no draft the outcome is
     * `unchanged`. The draft is bound to the document it was typed in and never applied to another.
     */
    commitDraft(focusCanvas?: boolean): Promise<TextEditOutcome>;
    /**
     * Selecting something else or changing page saves; another edit to the same drawing (formatting,
     * a move, undo) keeps the draft on the redrawn shape; a different file discards it.
     */
    render(state: ViewerState): void;
}
