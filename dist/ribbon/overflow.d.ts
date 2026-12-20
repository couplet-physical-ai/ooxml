import { type ScrollMoreLabel } from './scroll-more.js';
/**
 * Ribbon overflow: when a panel is narrower than its groups, collapse groups in priority order
 * into dropdown buttons that show each group's live controls in a panel under it. The panel
 * scrolls only when even that is not enough, as Word and Excel do when a window narrows.
 *
 * A product supplies how its icons are drawn and which command buttons end the dropdown; the
 * folding itself is the same for every product. Panels are `.ribbon-panel` elements holding
 * `.ribbon-group` children, each with `data-label` and optionally `data-caption`.
 */
export interface RibbonOverflowOptions {
    /**
     * Accessible name of the pinned "more" chevron shown while folded groups still overflow: a
     * string, or a function of the panel that is re-read on every sync (so a locale change applies).
     * Default `'More'`.
     */
    moreLabel?: ScrollMoreLabel;
    /** Draws the icon `name` at `size` pixels (the product's own glyph set). */
    icon(doc: Document, name: string, size: number): Node;
    /** Icon of a folded group's button, by the group's `data-label`. */
    groupIcons: Readonly<Record<string, string>>;
    /** Icon for a group missing from `groupIcons`. */
    fallbackIcon: string;
    /** Selector of the ribbon element that owns the dropdown panel. */
    ribbon: string;
    /** Selector of the command buttons whose click ends the dropdown (selects keep it open). */
    command: string;
    /** Writes the caption under a folded group's button (default: its text content). */
    setCaption?(span: HTMLElement, label: string): void;
    /** Give the dropdown the group's natural width (for groups whose layout depends on it). */
    naturalWidth?: boolean;
    /** Collapse lower priorities first. Equal priorities collapse from right to left. */
    groupPriority?(group: HTMLElement): number;
    /** Reserve room for painted (`::after`) group captions so they never run into the next group. */
    reserveCaptions?: boolean;
    /** Give these groups the last chance to stay expanded when space runs out. */
    preferExpanded?(group: HTMLElement, panel: HTMLElement): boolean;
}
export interface RibbonOverflow {
    /** Folds groups of `panel` until it fits its width. */
    fitPanel(panel: HTMLElement): void;
    /** Keeps each panel of `root` fitted as it resizes. Returns a disposer. */
    attach(root: HTMLElement): () => void;
    /** Re-measures every panel of `root` (after a tab switch or a locale change). */
    refit(root: HTMLElement): void;
    /** Closes the open dropdown, putting its controls back; with `scope`, only one inside it. */
    close(scope?: Node): void;
}
export declare function createRibbonOverflow(options: RibbonOverflowOptions): RibbonOverflow;
