/**
 * New Slide from a layout, for every binding: the binding inserts a draft slide (one undo step),
 * then the core re-maps it onto the layout asynchronously (`PptxHandler.applyLayoutToSlide`) and
 * the binding fetches the layout's artwork. By the time both arrive the user (or an automation
 * call) may have edited the new slide; putting the re-mapped draft in its place then would throw
 * that edit away.
 *
 * @module render/inserted-slide-layout
 */
/**
 * What a binding does once a new slide's layout arrives:
 * - `replace`: the draft is still in place, untouched: the re-mapped slide takes its place, and
 *   the layout's artwork goes with it, completing the insertion's step (no step of its own);
 * - `artwork`: the slide was edited meanwhile (the same id, another object): the edit stays, and
 *   only the layout's artwork is taken;
 * - `none`: the slide is gone or has moved to a different layout.
 */
export type InsertedLayoutCompletion = 'replace' | 'artwork' | 'none';
/**
 * The completion for a new slide whose draft `placed` was put at an index that now holds
 * `current`. Compares by identity: every edit replaces the slide object.
 */
export declare function insertedLayoutCompletion(current: {
    readonly id: string;
} | undefined, placed: {
    readonly id: string;
}): InsertedLayoutCompletion;
/** The fields the helpers below read from a slide. */
export interface InsertedSlideLike {
    readonly id: string;
    readonly slideNumber?: number;
    readonly layoutPath?: string;
}
/** Where a new slide is now, and what completing its layout does there. */
export interface InsertedSlideLocation {
    /** The index of the slide with the draft's id, or -1 when it is gone. */
    readonly index: number;
    readonly completion: InsertedLayoutCompletion;
}
/**
 * Locate the new slide `placed` in `slides` by its id and say what its layout does there:
 * `replace` while it is still the draft (the same object, or the same content read back from the
 * shared document), `artwork` once it was edited, `none` once it is gone.
 */
export declare function locateInsertedSlide<T extends InsertedSlideLike>(slides: readonly T[], placed: T): InsertedSlideLocation;
/**
 * Complete a new slide's layout: the slides with `updated` (the draft re-mapped onto its layout)
 * in place of the draft, wherever the draft is now, with the slide number it has now. The same
 * array comes back unless the completion is `replace`.
 */
export declare function placeInsertedLayout<T extends InsertedSlideLike>(slides: T[], placed: T, updated: T): {
    readonly slides: T[];
    readonly completion: InsertedLayoutCompletion;
};
//# sourceMappingURL=inserted-slide-layout.d.ts.map