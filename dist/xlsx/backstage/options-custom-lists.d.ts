import type { BackstageHost } from './parts.js';
/**
 * Renders Excel's Edit Custom Lists manager inside the Advanced options pane (`pane-advanced`).
 * Built-in lists are read-only; user lists can be added, edited, deleted or imported from cells.
 */
export declare function renderCustomListsPane(pane: HTMLElement, host: BackstageHost): void;
