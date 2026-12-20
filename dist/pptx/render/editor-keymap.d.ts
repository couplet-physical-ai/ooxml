/**
 * The editor keymap: one source of truth for "what does this key do".
 *
 * The keymap is the part of the editor a user memorises, so it is also the part
 * that must be identical in every binding. Before this module each binding
 * carried its own hand-ported copy (a React `switch`, a Vue matcher table, an
 * Angular service, two vanilla/Svelte handlers), and they drifted: the nudge
 * step was 2/20 in two of them and 1/10 in the other three, Ctrl+A existed in
 * three, Ctrl+G in one, and `?` in one. Key-to-action resolution therefore lives
 * here, framework-free and unit-testable, and each binding only supplies the
 * guard state and the callbacks.
 *
 * The same drift recurred with Ctrl+F: all five bindings ship a find bar, but
 * only React and Vue ever hand-wired the chord to open it, so on Angular,
 * Svelte and Vanilla the shortcut fell through to the browser's own find (which
 * cannot see text inside the slide model). It is in the map now, which is the
 * point: a shortcut that is not here is a shortcut three bindings will miss.
 *
 * Deliberately NOT here: what "escape" or "toggleShortcuts" then does. Closing a
 * format painter, an inline editor, a context menu or the help panel is view
 * state that only the binding owns, so the map stops at naming the action.
 *
 * @module render/editor-keymap
 */
import type { SlideKeyFocus } from './slide-keyboard-focus.js';
export { NUDGE_LARGE, NUDGE_SMALL, editorNudgeDelta, editorSlideStep, } from './editor-keymap-arrows.js';
export { mapInlineEditorChord, mapInlineTextFormatKey } from './editor-keymap-chords.js';
export { isEditorTextInputTarget, isKeyOwnedByControl } from './editor-key-target.js';
export type { ControlKeyEvent } from './editor-key-target.js';
export type { InlineEditorChord, InlineEditorChordInput, InlineTextFormatProperty, } from './editor-keymap-chords.js';
/** A logical editor command produced by one key press. */
export type EditorKeyActionName = 'undo' | 'redo' | 'copy' | 'cut' | 'paste' | 'duplicate' | 'delete' | 'selectAll' | 'group' | 'ungroup' | 'nudge' | 'prevSlide' | 'nextSlide' | 'escape' | 'find' | 'findReplace' | 'toggleShortcuts' | 'alignLeft' | 'alignCenter' | 'alignRight' | 'alignJustify' | 'increaseFontSize' | 'decreaseFontSize' | 'copyFormat' | 'pasteFormat' | 'newSlide' | 'hyperlink' | 'clearFormatting' | 'cycleSelectionNext' | 'cycleSelectionPrev' | 'editText' | 'pasteSpecial';
/** Result of resolving one key press; `null` means "not ours, leave it alone". */
export interface EditorKeyResult {
    action: EditorKeyActionName | null;
    /** Horizontal nudge in slide pixels (only set when `action === 'nudge'`). */
    dx?: number;
    /** Vertical nudge in slide pixels (only set when `action === 'nudge'`). */
    dy?: number;
}
/** Keyboard event shape consumed by {@link mapEditorKey}. */
export interface EditorKeyInput {
    key: string;
    ctrlKey?: boolean;
    metaKey?: boolean;
    shiftKey?: boolean;
    altKey?: boolean;
}
/** The binding state the keymap gates on. */
export interface EditorKeyGuard {
    /** Editing is enabled on the host. */
    canEdit: boolean;
    /** A slide show is running; the show keymap owns the keyboard instead. */
    isPresenting: boolean;
    /** At least one element is selected. */
    hasSelection: boolean;
    /** False leaves paste to the browser/host when no internal paste is available. */
    canPaste?: boolean;
    /** An inline text or table-cell editor is open. */
    isEditingText: boolean;
    /** A drawing tool other than the selection arrow is armed. */
    isDrawing: boolean;
    /** The event originated in an `<input>`, `<textarea>`, `<select>` or contenteditable. */
    isTextInputTarget: boolean;
    /**
     * Where the key press sits relative to the slide (see `slideKeyFocus`): Tab
     * walks the objects only once the user has gone into the slide.
     */
    slideFocus: SlideKeyFocus;
}
/**
 * Resolve one key press to an editor command.
 *
 * Order is load-bearing:
 *  1. the mode gate (no editing while presenting or on a read-only host);
 *  2. `Escape`, which stays live even mid-edit so it can always cancel;
 *  3. Ctrl/Cmd+F and Ctrl/Cmd+H, live mid-edit for the same reason (see below);
 *  4. the live-format chords (alignment, font size, format painter, hyperlink,
 *     clear formatting), which survive the typing gate but only when the key
 *     press targets our own text (mid-edit, or a selection with nothing else
 *     focused) so a foreign input field is never hijacked;
 *  5. the typing gates, so every other shortcut never fires out of a text field;
 *  6. `?` and Ctrl/Cmd+`/` (one command, two keys), before the other chords,
 *     because `?` is a bare printable key;
 *  7. Delete/Backspace, Enter and Tab on the slide (selection cycling), chords,
 *     arrows.
 *
 * Selection-gated commands (copy, cut, duplicate, delete, nudge, group,
 * ungroup) return `null` with an empty selection rather than firing a no-op, so
 * the caller does not `preventDefault()` a key it did not act on. Undo, redo,
 * paste, select-all and the help panel are not selection-gated.
 */
export declare function mapEditorKey(input: EditorKeyInput, guard?: Partial<EditorKeyGuard>): EditorKeyResult;
//# sourceMappingURL=editor-keymap.d.ts.map