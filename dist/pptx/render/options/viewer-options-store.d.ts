import type { ToolbarTabId } from '../toolbar-actions.js';
import type { StoredViewerOptions, ViewerOptionPrimitive, ViewerOptions, ViewerOptionsGroupId } from './viewer-options.js';
import type { ViewerOptionsConstraints } from './viewer-options-constraints.js';
/**
 * Framework-neutral store behind the File > Options dialog.
 *
 * Holds a `ViewerOptions` snapshot, notifies subscribers on change, and
 * persists a sparse diff into the shared `pptx-viewer-prefs` localStorage
 * entry so choices survive reloads in every binding.
 */
export type ViewerOptionsListener = (options: ViewerOptions) => void;
export interface ViewerOptionsStore {
    getOptions(): ViewerOptions;
    /** Replace the whole snapshot (e.g. hydrating from a host prop). */
    setOptions(next: ViewerOptions): void;
    /** Set one primitive value; ignores unknown keys and mismatched types. */
    setValue(group: ViewerOptionsGroupId, key: string, value: ViewerOptionPrimitive): void;
    getValue(group: ViewerOptionsGroupId, key: string): ViewerOptionPrimitive | undefined;
    /** Toggle a ribbon tab's visibility. The File tab is always kept visible. */
    setRibbonTabHidden(tabId: ToolbarTabId, hidden: boolean): void;
    setQuickAccessCommands(commandIds: readonly string[]): void;
    /** Reset every option (or one tab-group) back to defaults. */
    reset(group?: ViewerOptionsGroupId): void;
    subscribe(listener: ViewerOptionsListener): () => void;
    /**
     * Subscribe to ONE projection of the options, woken only when that
     * projection changes.
     *
     * `subscribe` above wakes on every option change, which in a binding means
     * the whole options consumer re-renders because the user toggled something
     * unrelated. A ribbon control that reads `ribbon.hiddenTabIds` should not
     * care that an autosave interval moved (issue #145).
     *
     * IMPORTANT for array/object slices: every write here deep-clones the whole
     * options object (`cloneViewerOptions`), so a nested array is a NEW array
     * after ANY change, even one that did not touch it. Under the default
     * `Object.is` such a selector would fire on every write and buy nothing.
     * Pass a value equality for those, e.g. the shared `sameArray`.
     */
    subscribeSelector<T>(selector: (options: ViewerOptions) => T, listener: (value: T, previous: T) => void, isEqual?: (a: T, b: T) => boolean): () => void;
    /**
     * Apply several option writes as ONE notification, so a multi-field
     * operation costs a single render instead of one per field.
     */
    batch(write: () => void): void;
    /**
     * Apply host constraints (see `ViewerOptionsConstraints`): `locked` values
     * are forced in and every later write to them is ignored; `defaults`
     * replace the built-in defaults for settings the user never saved, and
     * become what `reset` returns to. Replaces any previous constraints.
     */
    setConstraints(constraints: ViewerOptionsConstraints): void;
    /** True when the host locked `<group>.<key>`. */
    isLocked(group: ViewerOptionsGroupId, key: string): boolean;
}
export interface ViewerOptionsStoreInit {
    /** Seed values layered over defaults before persisted values are applied. */
    initial?: StoredViewerOptions;
    /** Skip localStorage entirely (hosts that own persistence themselves). */
    persist?: boolean;
}
export declare function createViewerOptionsStore(init?: ViewerOptionsStoreInit): ViewerOptionsStore;
//# sourceMappingURL=viewer-options-store.d.ts.map