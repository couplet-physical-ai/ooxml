/**
 * A cue that the ribbon's tab strip scrolls. The shared `office-ui-ribbon` already snaps its tabs
 * and keeps the active one in view; when more tabs lie past either edge this marks the ribbon
 * with `data-tabs-start` or `data-tabs-end`, which fade that edge (ribbon-tabs.css). A chevron in
 * the ribbon's `end` slot scrolls the strip by a page, wrapping back to the first tab from the
 * end. Returns a disposer.
 */
export declare function wireRibbonTabCue(ribbon: HTMLElement, label?: () => string): () => void;
