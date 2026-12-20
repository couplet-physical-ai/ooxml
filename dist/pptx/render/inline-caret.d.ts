/**
 * Focus behaviour helper: collapse the selection to the very end of `el`'s
 * content. Safe to call right after mounting/seeding a contenteditable.
 */
export declare function placeCaretAtEnd(el: HTMLElement): void;
/** A screen point (the click that opened the editor). */
export interface CaretPoint {
    clientX: number;
    clientY: number;
}
/**
 * Remember where the click that opens an inline editor landed. PowerPoint puts
 * the insertion point where you click a selected shape's text -- in a card's
 * title, not after its last word -- so a binding records the click here just
 * before it switches the element into editing, and the editor picks it up on
 * mount ({@link takePendingCaretPoint}). One-shot and short-lived, so a stale
 * click can never move a later editor's caret.
 */
export declare function setPendingCaretPoint(point: CaretPoint | null): void;
/** The recorded click, once (see {@link setPendingCaretPoint}); `null` when none or expired. */
export declare function takePendingCaretPoint(): CaretPoint | null;
/**
 * Put the caret at `point` inside `el` (where the user clicked), or at the end
 * when there's no point or it isn't over `el`'s text -- the
 * {@link placeCaretAtEnd} contract.
 */
export declare function placeCaretAt(el: HTMLElement, point: CaretPoint | null | undefined): void;
//# sourceMappingURL=inline-caret.d.ts.map