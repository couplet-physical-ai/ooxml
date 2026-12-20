/**
 * The user's own Customize Ribbon layout, kept on this device like Word's: the commands they
 * hid, the order of the groups on each tab and the order of the commands in each group. Keys
 * are stable: a tab by its key (`home`), a group by `<tab>:<English group name>` and a command by
 * its action id, so a locale change or a new release keeps the layout.
 */
export interface RibbonLayout {
    readonly hidden: readonly string[];
    /** Group keys per tab key, in the order the user chose. */
    readonly groups: Readonly<Record<string, readonly string[]>>;
    /** Command ids per group key, in the order the user chose. */
    readonly commands: Readonly<Record<string, readonly string[]>>;
}
export declare const EMPTY_RIBBON_LAYOUT: RibbonLayout;
/** The localStorage key of the layout. */
export declare const RIBBON_LAYOUT_KEY = "ooxml.docx.ribbonLayout";
/** Reads a stored layout, dropping anything malformed. */
export declare function normalizeRibbonLayout(value: unknown): RibbonLayout;
export declare const readRibbonLayout: () => RibbonLayout;
export declare const writeRibbonLayout: (value: RibbonLayout) => void;
/** Controls whose action id names a command, as Customize Ribbon lists them. */
export declare const LISTED_CONTROLS = "button[aria-label]:not(.ribbon-launcher):not(.ribbon-overflow-button):not(.style-tile), select[aria-label], input[aria-label]";
export declare const groupKey: (panel: HTMLElement, group: HTMLElement) => string;
/** The groups of a tab, in their current order. */
export declare const groupsOf: (panel: HTMLElement) => HTMLElement[];
/**
 * The movable pieces of a group: each command, or the wrapper that draws it with its caret or
 * menu, keyed by its first command's id. A move swaps two pieces, so every row and stack keeps
 * as many pieces as it had and the group's shape stays Word's.
 */
export declare function commandUnits(group: HTMLElement): Array<{
    id: string;
    unit: HTMLElement;
}>;
/** Arranges the groups and commands of every tab as `layout` says (the default order when empty). */
export declare function applyRibbonOrder(toolbar: HTMLElement, layout: RibbonLayout): void;
/** `keys` with `key` swapped with its neighbour `by` places away; unchanged at either end. */
export declare function moveKey(keys: readonly string[], key: string, by: -1 | 1): string[];
/** Writes the layout, arranges the ribbon with it and lets the ribbon fold its groups again. */
export declare function arrangeRibbon(ribbon: HTMLElement, layout: RibbonLayout): void;
