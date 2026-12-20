import type { OfPieGeom, SliceAngle } from './chart-ofpie-split.js';
import type { SvgLine, SvgPath, SvgRect, SvgText } from './chart-view-model.js';
/** A bold centred value label for a slice / bar segment. */
export declare function sliceLabel(x: number, y: number, value: number): SvgText;
/**
 * Secondary pie plot: expands the aggregated "Other" slice into its points.
 * `startAngle` is where its first slice begins (PowerPoint starts it where the
 * primary "Other" slice ends; see `buildOfPieViewModel`).
 */
export declare function buildSecondaryPie(geom: OfPieGeom, secondaryValues: number[], fills: string[], showLabels: boolean, startAngle?: number): {
    primitives: SvgPath[];
    labels: SvgText[];
};
/** Secondary bar plot (bar-of-pie): a vertical stack of the secondary points. */
export declare function buildSecondaryBar(geom: OfPieGeom, secondaryValues: number[], fills: string[], showLabels: boolean): {
    primitives: SvgRect[];
    labels: SvgText[];
};
/**
 * Two connector lines (c:serLines) from the rim ends of the "Other" slice to
 * the secondary plot: its top and bottom points for a pie, its left corners
 * for a bar. PowerPoint draws them solid, thin and grey (the built-in
 * `tx1` 35% line; COM-verified charts-com.pptx slides 5 and 6).
 */
export declare function buildSerLines(geom: OfPieGeom, otherAngle: SliceAngle, toBar: boolean): SvgLine[];
/** The secondary bar's box (bar-of-pie), shared by the bar and its serLines. */
export declare function secondaryBarBox(geom: OfPieGeom): {
    x: number;
    y: number;
    w: number;
    h: number;
};
//# sourceMappingURL=chart-ofpie-secondary.d.ts.map