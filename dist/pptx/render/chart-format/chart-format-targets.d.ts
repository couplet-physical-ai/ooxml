/**
 * The chart elements a PowerPoint Format pane can target, in the order
 * PowerPoint lists them in Chart Format > Current Selection and in the pane's
 * element picker. Captions and pane titles come from the shared chart Format
 * pane (`src/ui/src/chart/format-pane-targets.ts`), whose `chartFormat.*` keys
 * this module maps onto PowerPoint's `pptx.chartFormat.*` dictionary.
 *
 * @module render/chart-format/chart-format-targets
 */
import type { PptxChartData, PptxChartFormatTarget, PptxChartFormatTargetKey } from 'ooxml-core/pptx';
import { type ChartFormatDescribe } from '../../../chart/format-pane-targets.js';
import type { ChartFormatTargetOption, ChartFormatText } from '../../../chart/format-pane-types.js';
export type { ChartFormatTargetOption, ChartFormatText } from '../../../chart/format-pane-types.js';
/** The PowerPoint dictionary key of a shared chart Format caption key. */
export declare const pptxChartFormatKey: (key: string) => string;
/** The facts captions need about `data`. */
export declare function describePptxChart(data: PptxChartData): ChartFormatDescribe;
/** The picker caption of `target`. */
export declare function chartFormatTargetLabel(data: PptxChartData, target: PptxChartFormatTarget): ChartFormatText;
/** The pane heading for `target` ("Format Chart Area", "Format Axis", ...). */
export declare const chartFormatPaneTitle: (target: PptxChartFormatTarget) => ChartFormatText;
/** Every element of `data` a Format pane can target, in PowerPoint's picker order. */
export declare function listChartFormatTargets(data: PptxChartData): ChartFormatTargetOption[];
/** A valid target of `data` the picker does not list (a deleted axis), or undefined. */
export declare function resolveUnlistedChartFormatTarget(data: PptxChartData, key: PptxChartFormatTargetKey): ChartFormatTargetOption | undefined;
/**
 * `key` when it names an element `data` still has, else the chart area (the
 * target a stale key falls back to after the element was removed).
 */
export declare function resolveChartFormatTarget(data: PptxChartData | undefined, key: PptxChartFormatTargetKey | undefined): ChartFormatTargetOption;
/** Resolve a {@link ChartFormatText} with a PowerPoint translator that echoes unknown keys. */
export declare function translateChartFormatText(value: ChartFormatText, t: (key: string, params?: Readonly<Record<string, string | number>>) => string): string;
//# sourceMappingURL=chart-format-targets.d.ts.map