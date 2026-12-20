import type { DerivedAdjustmentHandle } from './shape-adjustment-model.js';
/**
 * The adjust handles for a preset at the given box and adjustment values, in
 * `avLst` declaration order (`adj`/`adj1` first, as PowerPoint lists them).
 *
 * Returns an empty array for a preset with no adjustable parameter, and skips
 * any single key whose value moves no vertex at all.
 */
export declare function derivePresetAdjustmentHandles(presetName: string | undefined, width: number, height: number, adjustments?: Record<string, number>): DerivedAdjustmentHandle[];
//# sourceMappingURL=shape-adjustment-handles.d.ts.map