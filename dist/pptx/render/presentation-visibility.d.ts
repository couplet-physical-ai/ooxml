/** Binding callbacks invoked alongside the built-in media pause/resume. */
export interface PresentationVisibilityOptions {
    /**
     * Root that contains the presentation stage; only media inside it is
     * paused. Defaults to `document`.
     */
    root?: ParentNode;
    /** Cancel the pending auto-advance timer (show was backgrounded). */
    onHidden?: () => void;
    /** Re-arm the auto-advance timer for the current slide (show is live). */
    onVisible?: () => void;
}
/**
 * Attach the backgrounding handlers for a running presentation.
 *
 * @returns Detach function; it resumes nothing (a suspended show that exits
 *          presentation mode tears its media down anyway).
 */
export declare function attachPresentationVisibilityPause(options?: PresentationVisibilityOptions): () => void;
//# sourceMappingURL=presentation-visibility.d.ts.map