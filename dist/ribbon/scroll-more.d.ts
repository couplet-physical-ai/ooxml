/**
 * Adds the shared touch-target and "more" chevron rules once to the tree that holds `node`: its
 * shadow root when an editor renders inside one, otherwise the document head.
 */
export declare function ensureRibbonTouchStyle(node: Node): void;
/**
 * The accessible name of the chevron: a fixed string, or a function of the panel it sits in. The
 * function is called on every sync, so a locale change applies without rebuilding the options.
 */
export type ScrollMoreLabel = string | ((panel: HTMLElement) => string);
/**
 * Pins a "more" chevron to the end of `panel` while its content still overflows (even after
 * every group is folded). It sticks inside the visible area; a press scrolls the panel on by one
 * page and wraps back to the start at the end.
 */
export declare function syncScrollMore(panel: HTMLElement, label?: ScrollMoreLabel): void;
