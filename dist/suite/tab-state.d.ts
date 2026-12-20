/**
 * The suite's tab model: a pure list of tabs and which one is active, with no DOM and no host
 * assumptions, so the web shell and the desktop shell drive the same code. Every tab is one app
 * (and the framework demo or editor it runs on); the same app may be open in several tabs. Home is
 * not a tab: it is the state where nothing is active.
 */
export interface SuiteTab {
    readonly id: string;
    readonly app: string;
    readonly framework: string;
    /** Pinned tabs sit first, show only their icon and cannot be closed by accident. */
    readonly pinned: boolean;
}
export interface SuiteTabState {
    readonly tabs: readonly SuiteTab[];
    /** The active tab's id, or null for Home. */
    readonly active: string | null;
}
export declare const EMPTY_SUITE_STATE: SuiteTabState;
/** Read a persisted state, dropping anything malformed, duplicated or pointing at a missing tab. */
export declare function parseSuiteState(value: unknown): SuiteTabState;
export declare function openSuiteTab(state: SuiteTabState, app: string, framework: string, id: string): SuiteTabState;
/** Activate a tab; an unknown id or null means Home. */
export declare function activateSuiteTab(state: SuiteTabState, id: string | null): SuiteTabState;
/**
 * Close a tab. Closing the active one activates its right neighbour, else the left one, else
 * Home, as browser tab strips do.
 */
export declare function closeSuiteTab(state: SuiteTabState, id: string): SuiteTabState;
export declare function setSuiteTabFramework(state: SuiteTabState, id: string, framework: string): SuiteTabState;
/** Titles for the strip: the app name, numbered from the second tab of the same app on. */
export declare function suiteTabTitles(tabs: readonly SuiteTab[], nameOf: (app: string) => string): Map<string, string>;
/** An id no live tab uses. */
export declare function newSuiteTabId(tabs: readonly SuiteTab[]): string;
/** Stable partition: pinned tabs first, every group keeping its order. */
export declare function pinnedFirst(tabs: readonly SuiteTab[]): SuiteTab[];
/** Pin a tab (it joins the end of the pinned group) or unpin it (it leads the unpinned ones). */
export declare function pinSuiteTab(state: SuiteTabState, id: string, pinned: boolean): SuiteTabState;
/**
 * Move a tab to just before `beforeId` (the end when null). A tab never leaves its group: a
 * pinned tab stays among the pinned ones and an unpinned tab among the others.
 */
export declare function moveSuiteTab(state: SuiteTabState, id: string, beforeId: string | null): SuiteTabState;
/** Close every tab but this one; pinned tabs stay. */
export declare function closeOtherSuiteTabs(state: SuiteTabState, id: string): SuiteTabState;
/** Close the tabs after this one; pinned tabs stay. */
export declare function closeSuiteTabsToRight(state: SuiteTabState, id: string): SuiteTabState;
