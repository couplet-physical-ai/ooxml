/**
 * chart-editor-support.ts: the axis rows the advanced chart inspector exposes
 * and which chart types each of its conditional sections applies to. Split out of `chart-editor-options.ts`
 * (which re-exports everything here) to keep that catalogue under the file
 * size limit; consumers keep importing from the options module or the barrel.
 */
import type { PptxChartType } from 'ooxml-core/pptx';
/** Axis kinds the inspector exposes, with whether they carry a numeric scale. */
export declare const EDITABLE_AXIS_ROWS: ReadonlyArray<{
    type: 'valAx' | 'dateAx' | 'catAx';
    label: string;
    labelKey: string;
    hasScale: boolean;
}>;
/** Chart types that support clustered/stacked grouping modes. */
export declare const GROUPING_SUPPORTED_TYPES: ReadonlySet<PptxChartType>;
/** Chart types where trendlines are meaningful. */
export declare const TRENDLINE_SUPPORTED_TYPES: ReadonlySet<PptxChartType>;
/** Chart types where error bars are meaningful. */
export declare const ERROR_BAR_SUPPORTED_TYPES: ReadonlySet<PptxChartType>;
/** Value types that take a numeric amount (stdErr does not). */
export declare const ERROR_BAR_VALUE_TYPES: ReadonlySet<string>;
/** Chart types where series markers are meaningful. */
export declare const MARKER_SUPPORTED_TYPES: ReadonlySet<PptxChartType>;
/** Cartesian chart types where a per-series combo type makes sense. */
export declare const COMBO_SUPPORTED_TYPES: ReadonlySet<PptxChartType>;
/** Chart types where per-point slice explosion (pull-out) is meaningful. */
export declare const EXPLOSION_SUPPORTED_TYPES: ReadonlySet<PptxChartType>;
//# sourceMappingURL=chart-editor-support.d.ts.map