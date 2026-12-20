/**
 * Helpers for the products' ribbon popovers, which place themselves with viewport coordinates
 * (`position: fixed` and the anchor's client rectangle).
 */
/**
 * Lifts `pop` into the top layer where the browser supports popovers, so its fixed coordinates
 * are the viewport's even when a host ancestor has a transform, filter or layout containment that
 * would otherwise become its containing block and offset it. Call after `pop` is connected and
 * before measuring it. Browsers without popovers keep the plain fixed element.
 */
export declare function showInTopLayer(pop: HTMLElement): void;
/** Takes `pop` out of the top layer (if it is there) before it is removed. */
export declare function hideFromTopLayer(pop: HTMLElement): void;
/** Scrolls `item` to the middle of `list` without moving any scrollable ancestor of the list. */
export declare function centreInList(list: HTMLElement, item: HTMLElement): void;
/**
 * Places `pop` (connected, `position: fixed`) under the anchor rectangle `box`, or above it when
 * the window has more room there, and caps its height to the room on that side so a tall list or
 * gallery scrolls instead of running off the window. Horizontally it starts at the anchor's left
 * edge (`end`: ends at its right edge) and is kept on screen.
 */
export declare function placePopover(pop: HTMLElement, box: DOMRect, align?: 'start' | 'end'): void;
