/**
 * Series formats the flat series fields cannot draw: fill and line
 * transparency, outer shadow, glow and soft edges, pattern fills (a
 * `<pattern>` def of the preset tile, so the marks and the legend swatch
 * paint with it) and the 3-D Format bevel and contour of rectangular marks.
 *
 * @module render/chart-format/chart-format-render-series
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartSvgPatternDef } from '../chart-svg-def-types.js';
import type { ChartViewModel, SvgPrimitive, SvgRect } from '../chart-view-model-types.js';
/** The pattern defs and full-chart effect images one chart's formats add. */
export interface Images {
    defs: ChartSvgPatternDef[];
    idFor: (suffix: string) => string;
    width: number;
    height: number;
}
/** A full-chart rectangle painted with an SVG image of `body`. */
export declare function imageRect(images: Images, suffix: string, body: string): SvgRect;
/**
 * Series transparency, pattern fills, effects and bevels, applied to the
 * series' own marks. Returns the new primitives and the legend swatch
 * paints that changed (by legend entry index).
 */
export declare function applySeriesFormats(vm: ChartViewModel, data: PptxChartData, images: Images): {
    primitives: SvgPrimitive[];
    legendFills: Map<number, string>;
};
//# sourceMappingURL=chart-format-render-series.d.ts.map