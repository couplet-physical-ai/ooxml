/** Route a canvas marker to its thread, including when the task pane is already open. */
export declare function activateCommentMarker(event: {
    currentTarget: EventTarget | null;
    stopPropagation(): void;
}, open: () => void): void;
/** Focus a canvas marker's thread or the draft for a ribbon command. */
export declare function focusCommentsTaskPane(pane: HTMLElement, opener?: Element | null): void;
/** Adds the shared close control and keyboard behavior to a docked comments surface. */
export declare function attachCommentsTaskPane(pane: HTMLElement, { label, closeLabel, close }: {
    label: string;
    closeLabel: string;
    close: () => void;
}): () => void;
//# sourceMappingURL=comments-task-pane.d.ts.map