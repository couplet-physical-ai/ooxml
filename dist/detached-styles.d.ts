/**
 * Lets the browser drop the cached styles of `element`'s tree once the current task ends, when
 * `element` is still detached by then (a move between parents keeps its styles). Calls made in
 * one task share a single stylesheet change. Call it from `disconnectedCallback`.
 */
export declare function releaseDetachedStyles(element: Element): void;
