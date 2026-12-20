/**
 * Builds the descriptor of a chart Format task pane for one chart element
 * from a {@link ChartFormatSource}. Moved from PowerPoint's
 * `render/chart-format/chart-format-pane-model.ts`, which now passes its own
 * source.
 *
 * @module chart/format-pane-model
 */
import type { ChartFormatTarget } from 'ooxml-core/chart';
import type { ChartFormatPaneMode, ChartFormatPaneModel, ChartFormatTab, ChartFormatTabId, ChartFormatTargetOption } from './format-pane-types.js';
import type { ChartFormatSource } from './format-pane-view.js';
/** `key` when it names an element of `source`, else its first target (the chart area). */
export declare function resolveChartFormatSourceTarget(source: ChartFormatSource | undefined, key: string | undefined): ChartFormatTargetOption;
/** The tabs `target` shows in `mode`, in Office's order. */
export declare function chartFormatSourceTabs(source: ChartFormatSource, target: ChartFormatTarget, mode?: ChartFormatPaneMode): ChartFormatTab[];
/**
 * The pane for `targetKey` with `tab` open, in Chart Options or Text Options
 * `mode`. A stale target falls back to the source's first target, Text Options
 * on an element without text to Chart Options, and a tab the target lacks to
 * the mode's first tab. A `flat` source gets every chart section on one page.
 */
export declare function buildChartFormatModel(source: ChartFormatSource, targetKey: string | undefined, tab?: ChartFormatTabId, mode?: ChartFormatPaneMode): ChartFormatPaneModel;
