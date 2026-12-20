/** One region of a product window: a pane F6 stops on. */
export interface WindowRegion {
    /** Matches the region's container inside the scope; the first match is the region. */
    selector: string;
    /**
     * Matches the stop inside the region that takes focus, instead of the region's own first
     * stop: a message composer hands the keyboard to its text box, not to its Attach button.
     */
    entry?: string;
    /** Takes focus itself and says so; false falls back to the entry stop. */
    focus?: (region: HTMLElement) => boolean;
}
/** Where the regions are looked up: a document, a shadow root or an element of the window. */
export type RegionScope = Document | DocumentFragment | Element;
/**
 * Where focus lands in a region: the stop `entry` names, else its current item (the selected tab,
 * the open page), else its first stop. A region with no stop of its own takes focus itself.
 */
export declare function regionEntryStop(region: HTMLElement, entry?: string): HTMLElement;
/**
 * Moves focus to the next (`1`) or previous (`-1`) region of the window, as F6 and Shift+F6 do.
 * Returns false when the window shows no region to move to. With focus outside every region the
 * walk starts at the first region, or the last one going backwards, so the key always lands.
 */
export declare function moveRegionFocus(scope: RegionScope, regions: readonly WindowRegion[], direction: 1 | -1): boolean;
/** The direction a key press moves the regions: F6 forwards, Shift+F6 back, else nothing. */
export declare function regionKeyDirection(event: KeyboardEvent): 1 | -1 | undefined;
