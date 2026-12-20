/**
 * Pure merge and list-edit helpers behind the imperative customisation API.
 *
 * @module render/customization/customization-merge
 */
import type { ViewerCustomization } from './customization-types.js';
/**
 * Merge `patch` over `base`, one level deep: each section object (`ribbon`,
 * `options`, `backstage`, `contextMenu`, `keyboard`) merges field by field,
 * and within a section a list or record in `patch` REPLACES the one in
 * `base`. Top-level lists (`hiddenPanels`, `disabledFeatures`, ...) replace
 * too. A field explicitly set to `undefined` in `patch` clears it.
 */
export declare function mergeCustomization(base: ViewerCustomization, patch: ViewerCustomization): ViewerCustomization;
/** `list` with `value` added (once) or removed. */
export declare function toggleInList<T>(list: readonly T[] | undefined, value: T, present: boolean): T[];
/** `record` with `key` set to `value`, or removed when `value` is undefined. */
export declare function withRecordEntry<K extends string, V>(record: Partial<Record<K, V>> | undefined, key: K, value: V | undefined): Partial<Record<K, V>>;
//# sourceMappingURL=customization-merge.d.ts.map