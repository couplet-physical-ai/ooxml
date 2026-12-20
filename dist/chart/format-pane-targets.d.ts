/**
 * Captions of the chart elements a Format pane can target, in the words
 * PowerPoint and Excel use in the element picker and the pane heading. Moved
 * from PowerPoint's `render/chart-format/chart-format-targets.ts`; the
 * chart-specific facts (axis orientation, series names) come from the source.
 *
 * @module chart/format-pane-targets
 */
import type { ChartFormatTarget } from 'ooxml-core/chart';
import type { ChartFormatTargetOption, ChartFormatText } from './format-pane-types.js';
import type { ChartFormatAxisInfo } from './format-pane-view.js';
/** The chart facts captions need. */
export interface ChartFormatDescribe {
    axis(axisIndex: number): ChartFormatAxisInfo | undefined;
    seriesName(seriesIndex: number): string;
}
/** The picker caption of `target`. */
export declare function chartFormatTargetLabel(target: ChartFormatTarget, describe: ChartFormatDescribe): ChartFormatText;
/** The pane heading for `target` ("Format Chart Area", "Format Axis", ...). */
export declare function chartFormatPaneTitle(target: ChartFormatTarget): ChartFormatText;
/** Picker entries for `targets`, captioned. */
export declare function chartFormatTargetOptions(targets: readonly ChartFormatTarget[], describe: ChartFormatDescribe): ChartFormatTargetOption[];
/** The chart area entry, what a stale or missing key falls back to. */
export declare const CHART_AREA_TARGET: ChartFormatTargetOption;
