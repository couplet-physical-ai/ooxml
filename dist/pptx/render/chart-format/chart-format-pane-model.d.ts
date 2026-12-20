/**
 * Builds the descriptor of PowerPoint's chart Format task pane for one chart
 * element: the shared chart Format pane model (`src/ui/src/chart`) over
 * {@link pptxChartFormatSource}.
 *
 * @module render/chart-format/chart-format-pane-model
 */
import type { PptxChartData, PptxChartFormatTargetKey } from 'ooxml-core/pptx';
import type { ChartFormatPaneMode, ChartFormatPaneModel, ChartFormatTab, ChartFormatTabId } from '../../../chart/format-pane-types.js';
/** The tabs `targetKey` shows in `mode`, in PowerPoint's order. */
export declare function chartFormatTabs(data: PptxChartData, targetKey: PptxChartFormatTargetKey | undefined, mode?: ChartFormatPaneMode): ChartFormatTab[];
/**
 * The pane for `targetKey` on `data` with `tab` open, in Chart Options or
 * Text Options `mode`. A stale target falls back to the chart area, Text
 * Options on an element without text to Chart Options, and a tab the
 * target lacks to the mode's first tab.
 */
export declare function buildChartFormatPaneModel(data: PptxChartData, targetKey: PptxChartFormatTargetKey | undefined, tab?: ChartFormatTabId, mode?: ChartFormatPaneMode): ChartFormatPaneModel;
//# sourceMappingURL=chart-format-pane-model.d.ts.map