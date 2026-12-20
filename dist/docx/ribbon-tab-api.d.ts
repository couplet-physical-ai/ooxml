/**
 * The tab row belongs to the shared `office-ui-ribbon`: it builds the tabs from the panels, keeps one
 * panel visible and renders the File button. Everything docx does to a tab is therefore done to its
 * panel, through these helpers, so no other module reaches into the ribbon's shadow root.
 */
export type RibbonElement = HTMLElement & {
    selected: string;
    focusTab(): void;
    focusFile(): void;
    setTabHidden(tab: string, reason: string, hidden: boolean): void;
    tabButton(tab: string): HTMLButtonElement | null;
    fileButton(): HTMLButtonElement | null;
};
/** The panel of tab `key` (`home`, `table`, `header-footer`...). */
export declare function panelOf(ribbon: ParentNode, key: string): HTMLElement | null;
/** Every panel, in tab order. */
export declare function panelsOf(ribbon: ParentNode): HTMLElement[];
/** The key of the tab that is showing. */
export declare function selectedTab(ribbon: HTMLElement): string;
export declare function selectTab(ribbon: HTMLElement, key: string): void;
/** Why a tab can be missing: the tools do not apply to the selection, or a customisation removed it. */
export type TabHiddenReason = 'contextual' | 'custom';
/** Hides or shows tab `key` for one reason; the shared ribbon shows it once no reason hides it. */
export declare function setTabHidden(ribbon: HTMLElement, key: string, reason: TabHiddenReason, hidden: boolean): void;
export declare const isTabHidden: (panel: HTMLElement) => boolean;
/** The rendered tab buttons, for focus and key tips only. */
export declare function tabButtons(ribbon: HTMLElement): HTMLButtonElement[];
/** The File button the ribbon renders. */
export declare function fileButton(ribbon: HTMLElement): HTMLButtonElement | null;
