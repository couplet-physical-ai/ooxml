/**
 * Slide pixels an unmodified arrow key moves the selection.
 *
 * PowerPoint nudges by the smallest unit it can draw, and the ribbon's position
 * boxes are authored in the same slide-pixel space the renderer lays out in, so
 * one arrow press must equal one slide pixel or the numbers in the inspector
 * disagree with what the keyboard does.
 */
export declare const NUDGE_SMALL = 1;
/** Slide pixels a Shift+arrow moves the selection (ten small steps). */
export declare const NUDGE_LARGE = 10;
/** Map an arrow key to a nudge delta in slide pixels, or `null` for other keys. */
export declare function editorNudgeDelta(key: string, large: boolean): {
    dx: number;
    dy: number;
} | null;
/**
 * The slide step a key takes in the editor, or `null` when it takes none.
 *
 * PageUp / PageDown move between slides in PowerPoint's Normal view even with
 * a shape selected; they never nudge. With nothing selected every arrow pages
 * too, as in PowerPoint's thumbnail pane: Left / Up go back, Right / Down go on.
 * With a selection the arrows nudge it instead (see {@link editorNudgeDelta}).
 */
export declare function editorSlideStep(key: string, hasSelection: boolean, withModifier: boolean): 'prevSlide' | 'nextSlide' | null;
//# sourceMappingURL=editor-keymap-arrows.d.ts.map