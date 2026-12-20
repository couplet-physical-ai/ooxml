/**
 * Ribbon overflow for ribbons built from `office-ui-ribbon-group` elements: when the visible tab
 * panel is narrower than its groups, the groups collapse from the right, each into the one button
 * the group element already draws (`data-collapsed`), and that button opens the group's commands
 * in a popup (`data-open`). This is what Office does when a window narrows; the panel scrolls only
 * when even the collapsed groups do not fit.
 *
 * `createRibbonOverflow` (overflow.ts) does the same for ribbons made of plain `.ribbon-group`
 * elements (Word, Excel) by moving their controls; here the controls never leave the group, so
 * the product's own listeners and state hooks keep working.
 */
import { type ScrollMoreLabel } from './scroll-more.js';
export interface RibbonGroupOverflowOptions {
    /**
     * Accessible name of the pinned "more" chevron shown while folded groups still overflow: a
     * string, or a function of the panel that is re-read on every sync (so a locale change applies).
     * Default `'More'`.
     */
    moreLabel?: ScrollMoreLabel;
    /** The registered icon of a collapsed group (by element); the group's `icon` attribute wins. */
    icon?(group: HTMLElement): string | undefined;
    /** Below this window width nothing collapses (a product's phone layout takes over). */
    minWidth?: number;
}
export interface RibbonGroupOverflow {
    /** Re-measures the visible panel now (after a tab switch or new tabs). */
    refit(): void;
    /** Closes the open group popup. */
    close(): void;
    destroy(): void;
}
/**
 * Collapses groups of `panel` from the right until it no longer overflows. Returns the labels of
 * the collapsed groups, rightmost first.
 */
export declare function fitRibbonGroups(panel: HTMLElement, options?: RibbonGroupOverflowOptions): string[];
/**
 * Keeps the visible panel of `ribbon` (an `office-ui-ribbon`) fitted as the ribbon resizes, the
 * tab changes and panels are added, and owns which collapsed group is open: a press on a
 * collapsed group's button toggles its popup; Escape, a click elsewhere or a command chosen in
 * the popup closes it.
 */
export declare function attachRibbonGroupOverflow(ribbon: HTMLElement, options?: RibbonGroupOverflowOptions): RibbonGroupOverflow;
