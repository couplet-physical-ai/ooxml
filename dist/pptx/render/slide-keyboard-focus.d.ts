/** Where a key press sits relative to the slide. */
export type SlideKeyFocus = 'outside' | 'pane' | 'objects';
/** The element a key event really came from, inside any open shadow root. */
export declare function editorKeyEventTarget(event: {
    target?: EventTarget | null;
    composedPath?: () => EventTarget[];
}): EventTarget | null;
/** Whether a key press from `target` is on the slide, and whether the slide was entered. */
export declare function slideKeyFocus(target: unknown): SlideKeyFocus;
/** Go into the slide's objects, unless it has none to walk. */
export declare function enterSlideObjects(target: unknown): void;
/** Come back out, so Tab moves on from the slide again. */
export declare function leaveSlideObjects(target: unknown): void;
/** Focus the slide of the viewer that holds `from` (a notes field, say), as its one Tab stop. */
export declare function focusSlidePane(from: unknown): boolean;
/** Enter on a selected object: open it for text editing, as a double-click does. */
export declare function editSlideObjectText(root: ParentNode, elementId: string | null | undefined): void;
/** Say which object Tab reached: selecting one moves no focus for a screen reader to follow. */
export declare function announceSlideObject(root: ParentNode, elementId: string): void;
/**
 * Move focus to the next or previous pane of the viewer. Returns false when the
 * viewer shows no pane to move to.
 */
export declare function moveEditorPaneFocus(viewport: HTMLElement, direction: 1 | -1): boolean;
/**
 * True when the key press belongs to a dialog over the editor, which keeps the keyboard
 * to itself. A host dialog that holds the whole viewer does not count.
 */
export declare function isInsideModal(event: {
    composedPath?: () => EventTarget[];
}): boolean;
/**
 * Make the slide viewport at or inside `host` the slide pane: one labelled Tab stop that the mouse
 * and F6 can enter, with F6 / Shift+F6 cycling the viewer's panes. Some bindings scroll an element
 * around the viewport and pass that, and a canvas can mount later, so the viewport is looked up
 * rather than held. Returns the detach function.
 */
export declare function attachSlideKeyboardFocus(host: HTMLElement, isActive: () => boolean): () => void;
//# sourceMappingURL=slide-keyboard-focus.d.ts.map