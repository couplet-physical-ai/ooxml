/** Capture can transfer from a touch's implicit child target to the gesture owner. */
export declare function ownsCaptureLoss(owner: Element, event: PointerEvent): boolean;
/** Scroll an editor viewport from one finger on empty canvas. */
export declare function trackPointerPan(owner: HTMLElement, start: PointerEvent, onMove: () => void, onEnd: () => void): () => void;
/** One pointer, one commit; cancellation restores the preview and never commits. */
export declare function trackPointerGesture(owner: HTMLElement, pointerId: number, callbacks: {
    move(event: PointerEvent): void;
    commit(event: PointerEvent): void;
    cancel(): void;
}): () => void;
