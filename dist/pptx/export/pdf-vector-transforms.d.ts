import type { Matrix } from './pdf-vector-display-list.js';
/** `local` is unset for a transform that is not flat (perspective, true 3-D). */
export type ElementTransforms = ReadonlyMap<Element, {
    local?: Matrix;
}>;
/** Viewport px to untransformed stage CSS px. */
export interface StageMeasure {
    originX: number;
    originY: number;
    /** Viewport px per stage CSS px (the stage's and its ancestors' scale). */
    scale: number;
}
/** Call `read` with the transforms inside `stage` off (see the module comment). */
export declare function neutraliseTransforms<T>(stage: HTMLElement, view: Window, read: (transforms: ElementTransforms, measure: StageMeasure) => T): T;
//# sourceMappingURL=pdf-vector-transforms.d.ts.map