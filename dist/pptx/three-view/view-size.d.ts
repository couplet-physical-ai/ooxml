import type { ThreeViewSize } from './types.js';
/** Device-pixel-ratio ceiling; beyond 2x the extra pixels are not worth the fill cost. */
export declare const MAX_DEVICE_PIXEL_RATIO = 2;
/** Pure: backing size for a layout box shown at `screenWidth` x `screenHeight` CSS px. */
export declare function computeThreeViewSize(layoutWidth: number, layoutHeight: number, screenWidth: number, screenHeight: number, devicePixelRatio: number): ThreeViewSize;
/** The linear part of a 2D transform: `x' = a x + c y`, `y' = b x + d y`. */
export interface Linear2D {
    a: number;
    b: number;
    c: number;
    d: number;
}
/**
 * The linear part of a computed `transform` (`matrix(...)` or `matrix3d(...)`,
 * the only forms `getComputedStyle` returns), or `null` for `none` or text it
 * cannot read.
 */
export declare function parseComputedTransform(value: string | undefined): Linear2D | null;
/** Scale factors of a 2D linear map, which a rotation leaves unchanged. */
export declare function matrixScale(m: Linear2D): {
    x: number;
    y: number;
};
/**
 * The scale the page applies to `element` through CSS transforms (`transform`
 * and the individual `scale` property) on it and its ancestors. Rotation and
 * translation do not change it.
 */
export declare function measureTransformScale(element: Element): {
    x: number;
    y: number;
};
/** Measure an element's {@link ThreeViewSize}. */
export declare function measureThreeViewSize(element: HTMLElement): ThreeViewSize;
/** Whether two sizes would draw differently. */
export declare function threeViewSizeChanged(a: ThreeViewSize, b: ThreeViewSize): boolean;
//# sourceMappingURL=view-size.d.ts.map