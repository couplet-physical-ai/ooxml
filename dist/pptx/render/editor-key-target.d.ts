/**
 * Classify the element a key press came from, for {@link ./editor-keymap}.
 *
 * Split out of `editor-keymap.ts` (file-size limit) and kept together because
 * both predicates answer the same question for every binding: "is this key
 * press aimed at the editor, or at some other control that owns it?"
 *
 * @module render/editor-key-target
 */
/**
 * True when a key press is the user typing into a field rather than driving the
 * editor. Kept here so every binding classifies the same targets: a binding that
 * forgot `<select>` would swallow the arrow keys of its own dropdowns.
 */
export declare function isEditorTextInputTarget(target: unknown): boolean;
/** The event fields {@link isKeyOwnedByControl} reads (a DOM `KeyboardEvent` satisfies it). */
export interface ControlKeyEvent {
    key: string;
    ctrlKey?: boolean;
    metaKey?: boolean;
    altKey?: boolean;
    defaultPrevented?: boolean;
    target?: EventTarget | null;
    composedPath?: () => EventTarget[];
}
/**
 * True when a bare navigation key (an arrow, a Page key, Home, End, Space, Enter, Delete or
 * Backspace, or Escape once claimed) belongs to the control it was pressed in rather than to the
 * editor: a context menu, a drop-down list, the ribbon's tab row or toolbar. Either the control
 * already claimed it (`preventDefault`), or the key came from inside an element whose role moves
 * through its own items. Every binding checks this before paging slides, nudging or deleting, so
 * ArrowDown in a slide's context menu moves the menu and not the deck. Chords (Ctrl, Cmd, Alt)
 * are never owned: Ctrl+Z still undoes from the ribbon, as in PowerPoint.
 */
export declare function isKeyOwnedByControl(event: ControlKeyEvent): boolean;
//# sourceMappingURL=editor-key-target.d.ts.map