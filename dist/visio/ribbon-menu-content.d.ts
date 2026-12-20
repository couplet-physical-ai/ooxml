/**
 * A ribbon menu's items are built the first time it opens. Home's Effects menu alone is ~660
 * nodes and Line ~310, so building every menu's items with the ribbon made each tab cost several
 * times what it shows. A menu keeps its trigger and its submenus (whose triggers take KeyTips)
 * and holds a comment where each item goes; the shared menu button's `office-menu-open` fills
 * them in just before it shows, and `visio-ribbon-menus-built` lets the viewer prepare the new
 * items as it prepared the ribbon (language, ScreenTip style, capabilities) and render its state
 * into them. Tell me builds every menu first, so it still lists every command.
 */
/** Dispatched (bubbling) from the ribbon's controls after menus got their items. */
export declare const RIBBON_MENUS_BUILT = "visio-ribbon-menus-built";
export type RibbonMenusBuiltEvent = CustomEvent<{
    menus: readonly HTMLElement[];
}>;
/** Runs `build` (which adds items to `menu`) the first time the menu opens. */
export declare function deferMenuContent(menu: HTMLElement, build: () => void): void;
/**
 * Where `create` will put an element in `menu` once it opens: a comment now, the element then,
 * so items keep their order among the submenus built at once.
 */
export declare function deferMenuItem(menu: HTMLElement, create: () => HTMLElement, first?: boolean): void;
/** True while `menu` waits for its first opening to build its items. */
export declare const menuContentPending: (menu: Element) => boolean;
/**
 * Builds the items of every menu under `root` that has not opened yet, submenus included, for
 * what needs every command at once (Tell me).
 */
export declare function buildAllMenuContent(root: ParentNode): void;
