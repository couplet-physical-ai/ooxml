/**
 * Where a group child really sits in the stage, for the device-pixel stroke snap.
 *
 * A child's `x` / `y` are relative to its group's box, and a group's own `x` / `y`
 * are rounded to whole pixels while the children keep the exact (unrounded)
 * offset from the exact group origin. The snap rounds ABSOLUTE stage positions,
 * so it needs the chain of ancestor groups: the position the child is painted at
 * (the sum of the ancestors' model `x` / `y`) and the position PowerPoint puts it
 * at (the sum of their exact origins, from `xEmu` / `yEmu` where those still
 * describe the model).
 *
 * Bindings render a group's children from the group element, and every one of
 * them calls {@link getGroupChildParentFill} there, which calls
 * {@link registerGroupChildren}: the child to group links are kept in a WeakMap,
 * so no binding has to thread a parent through its renderer props. A child that
 * was never registered reads as top level (the previous behaviour).
 *
 * A rotated or flipped ancestor group turns the child's axes: its strokes are
 * anti-aliased in PowerPoint's export too and are not snapped ({@link snapPlacement}
 * returns `undefined`).
 *
 * @module render/device-pixel-group
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { DeviceBox } from './device-pixel-exact.js';
/** Remember `group` as the parent of each of its children (idempotent, cheap). */
export declare function registerGroupChildren(group: PptxElement): void;
/** The absolute placement of an element: where it is painted and where PowerPoint paints it. */
export interface SnapPlacement {
    /** Painted position and size in stage pixels. */
    x: number;
    y: number;
    /** The box PowerPoint positions it at, in stage pixels. */
    exact: DeviceBox;
}
/**
 * The stage placement of `element`, or `undefined` when an ancestor group is
 * rotated or flipped (no snap). A top-level element places at its own `x` / `y`
 * and its {@link exactDeviceBox}, exactly as before.
 */
export declare function snapPlacement(element: PptxElement): SnapPlacement | undefined;
//# sourceMappingURL=device-pixel-group.d.ts.map