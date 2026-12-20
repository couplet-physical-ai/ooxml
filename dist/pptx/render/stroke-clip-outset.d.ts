export type Point = readonly [number, number];
/** How the outline joins its segments: SVG `stroke-linejoin` and `stroke-miterlimit`. */
export interface StrokeClipJoin {
    readonly join: 'miter' | 'round' | 'bevel';
    /** Longest miter, as a multiple of the line width, before it is bevelled. */
    readonly miterLimit: number;
}
/** Flatten absolute `M L H V C Q A Z` path data into polylines, or `undefined` for anything else. */
export declare function flattenPath(d: string): Point[][] | undefined;
/**
 * The clip a shape needs so a centred outline of `strokeWidth` shows in full:
 * the shape's own geometry plus a band of that width centred on its edge.
 *
 * @param clipPath    The resolved `path('...')` or `polygon(...)` clip.
 * @param strokeWidth Outline width in element pixels.
 * @param width       Element width in pixels.
 * @param height      Element height in pixels.
 * @param join        How the outline joins its segments; the corner pieces match it.
 * @returns A `path('...')` value, or the input unchanged when it cannot be widened.
 */
export declare function outsetClipPathForStroke(clipPath: string, strokeWidth: number, width: number, height: number, join?: StrokeClipJoin): string;
//# sourceMappingURL=stroke-clip-outset.d.ts.map