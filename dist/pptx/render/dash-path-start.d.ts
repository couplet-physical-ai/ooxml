/**
 * Where a dashed CLOSED outline starts.
 *
 * A dash pattern begins at the first point of the path it is applied to, so
 * which point that is shows in the picture: it fixes the phase of every dash
 * round the shape and where the odd, shortened dash of the closing seam lands.
 * PowerPoint's own exports (measured on 18 presets, rotated and flipped, with
 * an asymmetric custom dash so the direction shows too) start a closed outline
 * at the LAST vertex of the preset path and run through the closing segment
 * first. In ECMA-376's path order that is:
 *
 *  - `rect`: the bottom-left corner, up the left edge (the path is
 *    top-left, top-right, bottom-right, bottom-left);
 *  - `triangle`: the bottom-right corner, along the base to the left;
 *  - `roundRect`, `diamond`, `pentagon`, `hexagon`, the arrows, `plus`,
 *    `parallelogram`, `trapezoid`, `octagon`, `star5`, callouts and custom
 *    geometry: likewise the last vertex, forward through the closing edge.
 *
 * A path whose last point is its first (`heart`, `cloud`: the figure closes
 * itself) is not rotated. Ellipses are the exception: `ellipse` and
 * `flowChartConnector` start at the left-middle point and run COUNTER-clockwise.
 * Flips and rotations carry the same start with the shape: PowerPoint applies
 * them to the path, as the SVG overlay's transform does.
 *
 * Only a single closed sub-path of absolute `M L C Q A Z` is rewritten; open
 * paths and anything else come back unchanged.
 *
 * Pure and framework-agnostic.
 *
 * @module render/dash-path-start
 */
/**
 * The outline path data to dash so the pattern starts where PowerPoint starts
 * it. `shapeType` is the preset name as authored (not `getShapeType`, which
 * folds unknown presets into `rect`), or empty for custom geometry.
 */
export declare function dashStartPathData(d: string, shapeType?: string): string;
//# sourceMappingURL=dash-path-start.d.ts.map