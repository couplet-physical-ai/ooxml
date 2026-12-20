/** Closes whichever ribbon popover is open, or only one inside `scope`. */
export declare function closeRibbonPopover(scope?: Node): void;
/**
 * Shows `pop` under `anchor` and wires dismissal: Escape, a pointer press elsewhere, or `close()`.
 * Fixed positioning keeps it clear of the ribbon's overflow clipping. Returns false (and closes) when
 * the same anchor was already open, so the caret works as a toggle. Escape gives focus back to the
 * anchor unless `escaped` places it itself and returns true.
 */
export declare function mountPopover(anchor: HTMLElement, pop: HTMLElement, expanded: HTMLElement, align?: 'start' | 'end', escaped?: () => boolean): boolean;
/** Opens a swatch grid under the caret button `anchor`. */
export declare function openSwatchPopover(anchor: HTMLElement, choices: Array<[string, string]>, choose: (value: string) => void): void;
/**
 * Opens a scrolling list of `items` under a combo box, with `current` (an entry, or its index when
 * entries can repeat) marked and scrolled into view. Up/Down move through the entries, Enter
 * chooses, Escape closes. `preview` sets each entry in its own font face. `choose` gets the entry
 * and its index.
 */
export declare function openListPopover(anchor: HTMLElement, items: readonly string[], current: string | number, preview: boolean, choose: (value: string, index: number) => void): void;
