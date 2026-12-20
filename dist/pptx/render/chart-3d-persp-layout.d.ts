/**
 * PowerPoint's perspective 3D chart layout (`c:view3D/@rAngAx=0`) for the
 * cartesian families (line3D, area3D, surface3D): the plot box, the camera
 * that frames it (`chart-3d-persp-view.ts`), the value axis, where each
 * category and depth row sits, and the wall gridlines.
 *
 * Calibrated against `gt/chart-10..13,16`:
 *
 * - The box is 1 unit wide (categories), `boxHeight` tall and one category
 *   slot deep per depth row: a mark (area slab, line ribbon) is
 *   `slot / (1 + gapWidth)` deep and each row `mark * (1 + gapDepth)`, which
 *   with the 150/150 defaults is exactly one slot (fitted: 0.94-1.04).
 *   `standard` grouping (and line3D) gives each series a row, series 1 in
 *   front; stacked groupings share one row. A surface spans the whole floor.
 * - Categories sit at the slot centres (`c:crossBetween="between"`) or on the
 *   slot edges, first and last on the walls (`midCat`, area and surface's
 *   default).
 * - The value axis has no headroom (data topping out at 35 gets 0..35).
 * - The box fills a plot rect calibrated from the same exports, centred and
 *   floor-aligned; walls carry gridlines only, the floor its two outer edges.
 *
 * @module chart-3d-persp-layout
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { PerspLabel } from './chart-3d-persp-labels.js';
import type { PerspView } from './chart-3d-persp-view.js';
import type { ChartViewModel } from './chart-view-model-types.js';
export type { PerspLabel } from './chart-3d-persp-labels.js';
export type PerspKind = 'line' | 'area' | 'surface' | 'bar';
export type PerspGrouping = 'standard' | 'clustered' | 'stacked' | 'percentStacked';
/** A gridline segment in box space. */
export interface PerspGridline {
    from: readonly [number, number, number];
    to: readonly [number, number, number];
}
export interface PerspChartLayout {
    kind: PerspKind;
    grouping: PerspGrouping;
    view: PerspView;
    range: {
        min: number;
        max: number;
        majorUnit: number;
    };
    /** Values run along box x and categories up box y (a `c:barDir="bar"` bar chart). */
    horizontal: boolean;
    /** Box units per value unit, along the value axis. */
    valueScale: number;
    /** Position of each category along the category axis (box x, or box y when `horizontal`). */
    categoryX: number[];
    /** Number of depth rows and each row's depth. */
    rows: number;
    rowDepth: number;
    /** Depth of a slab or ribbon, centred in its row. */
    markDepth: number;
    /** Series colours, by series index. */
    colors: string[];
    gridlines: PerspGridline[];
    labels: PerspLabel[];
}
/** Series colours as the flat chart resolved them (legend swatches carry them). */
export declare function perspSeriesColors(chartData: PptxChartData, vm: ChartViewModel): string[];
/**
 * The perspective layout of a line3D / area3D / surface chart (or a bar3D
 * chart without right-angle axes), or `null`; `oblique` draws the same box
 * with a right-angle-axes projection.
 */
export declare function computePerspChartLayout(element: PptxElement, vm: ChartViewModel, options?: {
    oblique?: boolean;
}): PerspChartLayout | null;
//# sourceMappingURL=chart-3d-persp-layout.d.ts.map