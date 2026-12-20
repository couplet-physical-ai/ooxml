/** Arrow keys, Home and End move focus among `items` (the enabled ones); true when handled. */
export declare function roveFocus(event: KeyboardEvent, items: readonly HTMLElement[], vertical?: boolean): boolean;
/** Make `current` the one Tab stop among `items` (the first enabled one when it is missing). */
export declare function keepTabStop(items: readonly HTMLElement[], current?: HTMLElement | null): void;
/** The editor's regions in F6 order: explorer, code, bottom panel, toolbar (shown ones only). */
export declare function editorRegions(root: ShadowRoot | HTMLElement, code: HTMLElement | null): HTMLElement[];
/** Focus a region's own Tab stop (the code pane focuses its text). */
export declare function focusRegion(region: HTMLElement | undefined): void;
/** Arrow keys inside the toolbar or the bottom tab list (a tab follows focus); true when handled. */
export declare function roveEditor(root: ShadowRoot | HTMLElement, event: KeyboardEvent): boolean;
/** The index of the region holding focus, or -1. */
export declare function regionOf(regions: readonly (HTMLElement | null)[], active: Element | null): number;
/** Tab and Shift+Tab wrap inside `panel` (the editor shown as a modal dialog). */
export declare function trapTab(event: KeyboardEvent, panel: HTMLElement): void;
/**
 * Whether a key event comes from a modal box opened over the editor (the Remove confirmation, a
 * MsgBox): the editor's own keys (F5, F6, Tab kept inside) must leave it alone. `window` is the
 * editor's own window, which is a modal dialog itself when the editor is.
 */
export declare function fromNestedModal(event: Event, window: Element | null): boolean;
