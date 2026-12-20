/** Closes whichever ribbon popover is open, or only one inside `scope`. */
export declare function closeRibbonPopover(scope?: Node): void;
export declare function isPopoverOpen(): boolean;
/**
 * Shows `pop` under `anchor` (appended to the anchor's shadow root). Returns false, closing it,
 * when the same anchor was already open, so a caret works as a toggle.
 */
export declare function mountPopover(anchor: HTMLElement, pop: HTMLElement, expanded?: HTMLElement, onClose?: () => void): boolean;
/** Up/Down (and Home/End) move focus through `items`, wrapping. */
export declare function arrowNavigation(container: HTMLElement, selector: string): void;
export type MenuEntry = {
    label: string;
    icon?: string;
    shortcut?: string;
    disabled?: boolean;
    reason?: string;
    checked?: boolean;
    run(): void;
} | {
    separator: true;
};
/** A vertical command menu under `anchor`; the first enabled item takes focus. */
export declare function openMenu(anchor: HTMLElement, entries: MenuEntry[], label?: string): HTMLElement | null;
/** A scrolling option list under a combo box with `current` marked; `preview` sets each font. */
export declare function openList(anchor: HTMLElement, items: readonly {
    value: string;
    label: string;
}[], current: string, choose: (value: string) => void, options?: {
    preview?: boolean;
    expanded?: HTMLElement;
}): void;
