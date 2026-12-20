/**
 * One tab a host gives `items` directly: the tab row then draws these instead of reading tabs off
 * the panels (a product that renders its panels elsewhere, as PowerPoint's bindings do).
 */
export interface OfficeRibbonTabItem {
    readonly id: string;
    readonly label: string;
    /** Tints the tab as a contextual tab (`--office-ribbon-contextual`). */
    readonly contextual?: boolean;
    readonly keytip?: string;
    /** A tab that opens a dialog can require explicit activation after moving focus. */
    readonly activateOnFocus?: false;
    /** The tab's tooltip (a ScreenTip); none when absent. */
    readonly title?: string;
}
export interface RibbonTab {
    id: string;
    label: string;
    contextual: boolean;
    keytip?: string;
    keytipPanel?: string;
    title?: string;
}
/** The tabs of a host-given `items` list, in its order. */
export declare function tabsFromItems(items: readonly OfficeRibbonTabItem[]): RibbonTab[];
/** The tabs read off the shown panels, marking each panel as the tab panel it is. */
export declare function tabsFromPanels(panels: readonly HTMLElement[]): RibbonTab[];
/** The tab a navigation key moves to from `at`: Home, End and the arrows, wrapping. */
export declare function tabForKey<T>(tabs: readonly T[], at: number, key: string): T | undefined;
/** Scrolls the tab strip just enough to show `active` whole. */
export declare function revealTab(active: HTMLElement | null): void;
