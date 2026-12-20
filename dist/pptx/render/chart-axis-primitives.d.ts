import type { PptxChartAxisFormatting, PptxChartShapeProps } from 'ooxml-core/pptx';
import type { PlotLayout, SvgLine } from './chart-view-model.js';
export declare function buildVerticalTickMark(axisX: number, y: number, placement: PptxChartAxisFormatting['majorTickMark'], side: 'left' | 'right', length: number, shape: PptxChartShapeProps | undefined): SvgLine | undefined;
export declare function buildVerticalAxisLine(axis: PptxChartAxisFormatting | undefined, axisX: number, layout: PlotLayout): SvgLine | undefined;
export declare function buildStyledGridline(y: number, layout: PlotLayout, shape: PptxChartShapeProps | undefined, fallbackColor: string, fallbackWidth: number, fallbackDash: string | undefined, opacity: number | undefined): SvgLine;
/**
 * A vertical major/minor gridline spanning the full plot height at `x`.
 * `buildStyledGridline`'s counterpart for a scatter/bubble chart's X value
 * axis (`c:valAx/@axPos="b"`), which is a real numeric axis with its own
 * `c:majorGridlines`, not the category axis every other cartesian kind draws.
 */
export declare function buildVerticalStyledGridline(x: number, layout: PlotLayout, shape: PptxChartShapeProps | undefined, fallbackColor: string, fallbackWidth: number, fallbackDash: string | undefined, opacity: number | undefined): SvgLine;
//# sourceMappingURL=chart-axis-primitives.d.ts.map