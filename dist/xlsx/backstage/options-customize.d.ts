import type { BackstageHost } from './parts.js';
/**
 * Customize Ribbon, reduced to showing and hiding: every tab, group and command with a checkbox.
 * Unchecked commands go into `hiddenActions` (and the `ribbon-customize` event). Drawn into
 * `pane`, the slot the Options dialog shows for the Customize Ribbon category.
 */
export declare function renderCustomizeRibbon(pane: HTMLElement, host: BackstageHost): void;
