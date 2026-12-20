/**
 * Host constraints on the File > Options store: settings LOCKED to a fixed
 * value and host DEFAULTS that replace the built-in ones.
 *
 * Pure helpers; `createViewerOptionsStore` applies them on every write, so a
 * locked value cannot be changed from any path (the dialog, a ribbon toggle
 * writing through `setOptions`, a reset), and host defaults are never
 * persisted as if the user had chosen them.
 *
 * @module render/options/viewer-options-constraints
 */
import type { OptionsSettingValues } from '../customization/customization-types.js';
import type { StoredViewerOptions, ViewerOptionPrimitive, ViewerOptions, ViewerOptionsGroupId } from './viewer-options.js';
/** Locks and host defaults, both keyed `<group>.<key>`. */
export interface ViewerOptionsConstraints {
    locked?: OptionsSettingValues;
    defaults?: OptionsSettingValues;
}
/** Split `<group>.<key>`, rejecting ids that do not name a primitive option. */
export declare function parseOptionsSettingId(id: string): {
    group: ViewerOptionsGroupId;
    key: string;
} | null;
/** `options` with every locked value forced in (a new object; input untouched). */
export declare function applyLockedOptions(options: ViewerOptions, locked: OptionsSettingValues | undefined): ViewerOptions;
/** The built-in defaults with the host's defaults layered on top. */
export declare function buildOptionsBaseline(defaults: OptionsSettingValues | undefined): ViewerOptions;
/** True when `<group>.<key>` is locked. */
export declare function isOptionLocked(locked: OptionsSettingValues | undefined, group: ViewerOptionsGroupId, key: string): boolean;
/**
 * The sparse diff of `options` against `baseline`, minus locked settings, for
 * persistence: neither a host default nor a host lock is ever saved as the
 * user's own choice.
 */
export declare function diffOptionsAgainstBaseline(options: ViewerOptions, baseline: ViewerOptions, locked: OptionsSettingValues | undefined): Partial<Record<ViewerOptionsGroupId, Record<string, unknown>>>;
/**
 * Move every setting that still sits at the OLD baseline (and that the user
 * never saved) onto the NEW baseline, so changing a host default updates
 * users who have not touched that setting and leaves the rest alone.
 */
export declare function rebaseOptions(options: ViewerOptions, previousBaseline: ViewerOptions, nextBaseline: ViewerOptions, userSaved: ReadonlySet<string>): ViewerOptions;
/**
 * Add back the user's stored value for every locked setting. A host lock
 * forces a value for this session only: persisting while it holds must not
 * delete the choice the user saved, or another viewer on the same origin
 * without the lock would lose it.
 */
export declare function keepStoredLockedValues(diff: Partial<Record<ViewerOptionsGroupId, Record<string, unknown>>>, stored: StoredViewerOptions | undefined, locked: OptionsSettingValues | undefined): Partial<Record<ViewerOptionsGroupId, Record<string, unknown>>>;
/**
 * Give every setting that was locked and no longer is its user's value back:
 * the stored choice when there is one, otherwise the value it held when the
 * lock was applied (`ownValues`), otherwise the old baseline (which
 * `rebaseOptions` then moves to the new one).
 */
export declare function restoreUnlockedOptions(options: ViewerOptions, previousLocked: OptionsSettingValues | undefined, nextLocked: OptionsSettingValues | undefined, ownValues: ReadonlyMap<string, ViewerOptionPrimitive>, stored: StoredViewerOptions | undefined, previousBaseline: ViewerOptions): ViewerOptions;
//# sourceMappingURL=viewer-options-constraints.d.ts.map