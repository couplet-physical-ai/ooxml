/**
 * Chart Format > Current Selection: the element drop-down, Format Selection
 * and Reset to Match Style, drawn by the shared
 * `pptx-ui-ribbon-home-chart-selection` strip. Bindings build the state with
 * {@link chartSelectionHomeControls} and route its requests through
 * {@link dispatchChartSelectionRequest}.
 *
 * @module render/chart-format/chart-selection-strip
 */
import type { Translate } from 'ooxml-core/i18n';
import type { PptxChartData, PptxChartFormatTargetKey } from 'ooxml-core/pptx';
import type { RibbonHomeFamilySpec, RibbonHomeIntent, RibbonHomeViewState } from '../ribbon-home-spec.js';
export declare const CHART_SELECTION_ELEMENTS = "chartFormat.currentSelection.chartElements";
export declare const CHART_SELECTION_FORMAT = "chartFormat.currentSelection.formatSelection";
export declare const CHART_SELECTION_RESET = "chartFormat.currentSelection.resetToMatchStyle";
/** The strip's controls: PowerPoint's three-row Current Selection group. */
export declare const CHART_SELECTION_FAMILY: RibbonHomeFamilySpec;
export interface ChartSelectionInput {
    /** The selected chart's model, or undefined when no chart is selected. */
    chartData: PptxChartData | undefined;
    /** The current chart element (`chartArea`, `series:0`, ...). */
    targetKey: PptxChartFormatTargetKey | undefined;
    editable: boolean;
    translate: Translate;
}
/** The strip's state: the element rows (translated), the current one and gating. */
export declare function chartSelectionHomeControls(input: ChartSelectionInput): RibbonHomeViewState['controls'];
/** What a binding does for each Current Selection request. */
export interface ChartSelectionHandlers {
    /** The drop-down picked an element: make it the current one (the pane follows). */
    select(targetKey: PptxChartFormatTargetKey): void;
    /** Format Selection: open the Format pane on the current element. */
    formatSelection(): void;
    /** Reset to Match Style on the current element. */
    reset(): void;
}
/** Route a `home-request` from the Current Selection strip. */
export declare function dispatchChartSelectionRequest(intent: RibbonHomeIntent, handlers: ChartSelectionHandlers): void;
//# sourceMappingURL=chart-selection-strip.d.ts.map