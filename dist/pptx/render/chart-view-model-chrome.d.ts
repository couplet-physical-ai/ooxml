/**
 * chart-view-model-chrome.ts: chart chrome (value-axis gridlines/labels, zero
 * line, category labels) shared by the cartesian chart kinds. Split out of
 * `chart-view-model-layout.ts` to keep that module's plot layout math under
 * the repo's 300-LOC file guideline; re-exported by `chart-view-model.ts`.
 * Legend building (`buildLegend`) lives in `chart-legend-build.ts`, not here.
 *
 * @module chart-view-model-chrome
 */
import type { ValueRange } from './chart-view-model-scale.js';
import type { PlotLayout, SvgLine, SvgText } from './chart-view-model-types.js';
export declare const GRIDLINE_COLOR = "#e2e8f0";
export declare const AXIS_LABEL_COLOR = "#64748b";
export declare const ZERO_LINE_COLOR = "#94a3b8";
/**
 * Tick values for a range: one per major unit when the automatic scale supplied
 * one (it snapped the bounds to whole multiples, so this lands on round numbers
 * exactly as PowerPoint does), otherwise an even division of the span.
 * Exported for the transposed (horizontal-bar) axis builder.
 */
export declare function axisTickValues(range: ValueRange): number[];
export declare function buildGridlinesAndLabels(range: ValueRange, layout: PlotLayout, 
/**
 * `false` keeps the tick labels but draws no gridlines: a value axis whose
 * `c:majorGridlines` is absent (see `shouldRenderMajorGridlines`).
 */
showMajorGridlines?: boolean, 
/** The value axis's own text style, laid over the default tick label look. */
textStyle?: Pick<SvgText, 'fontSize' | 'fill' | 'fontWeight' | 'fontFamily'>): {
    gridlines: SvgLine[];
    axisLabels: SvgText[];
};
export declare function buildZeroLine(range: ValueRange, layout: PlotLayout): SvgLine | undefined;
export declare function buildCategoryLabels(categoryLabels: ReadonlyArray<string>, layout: PlotLayout, catSpacing: 'bar' | 'line'): SvgText[];
//# sourceMappingURL=chart-view-model-chrome.d.ts.map