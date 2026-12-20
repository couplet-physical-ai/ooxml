import type { ShapeStyle } from 'ooxml-core/pptx';
/** One stop of a shape's gradient fill, as the style stores it. */
export type ShapeFillStop = NonNullable<ShapeStyle['fillGradientStops']>[number];
/**
 * The stops `style` paints, sorted by position: its own when it has at least
 * two usable ones, else two stops from its fill colour to white (what a shape
 * switching to a gradient starts with).
 */
export declare function shapeFillStopsOf(style: ShapeStyle | undefined): ShapeFillStop[];
/** The style change that sets the gradient's stops to `stops`. */
export declare function shapeFillStopsPatch(stops: ShapeFillStop[]): Partial<ShapeStyle>;
/** Change stop `index` (re-sorted, so a moved stop keeps the list in order). */
export declare function editShapeFillStop(style: ShapeStyle | undefined, index: number, changes: Partial<ShapeFillStop>): Partial<ShapeStyle> | undefined;
/** Remove stop `index`; `undefined` when only two stops are left. */
export declare function removeShapeFillStop(style: ShapeStyle | undefined, index: number): Partial<ShapeStyle> | undefined;
/**
 * Add a stop halfway between the last two stops, in the colour of the stop it
 * follows, fully opaque.
 */
export declare function addShapeFillStop(style: ShapeStyle | undefined): Partial<ShapeStyle>;
//# sourceMappingURL=shape-fill-stops.d.ts.map