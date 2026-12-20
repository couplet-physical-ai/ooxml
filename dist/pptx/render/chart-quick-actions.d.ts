/**
 * chart-quick-actions.ts: PowerPoint's three floating quick-action icons
 * shown just outside a selected chart's top-right corner ("Chart Elements"
 * "+", "Chart Styles" paintbrush, "Chart Filters" funnel).
 *
 * {@link buildChartQuickActionsDescriptor} is the pure decision function
 * (CLAUDE.md Rule 2): given the selected element and its on-screen selection
 * box, it decides whether the three buttons should render, where they anchor,
 * and what each popover's checklist/gallery/list contains, all in
 * framework-neutral terms. Every binding does nothing but:
 *
 *   1. Render three small buttons at `descriptor.buttons[i].x/y/size`
 *      (already in the SAME coordinate space as the caller's `selectionBox`,
 *      e.g. on-screen CSS px after zoom, so no per-binding geometry is
 *      needed).
 *   2. Render each popover's list from `descriptor.elements` /
 *      `descriptor.filters` / `descriptor.styles`.
 *   3. On a checklist/gallery interaction, call straight into the existing
 *      shared mutation functions this descriptor's checked/applied state was
 *      computed from: {@link applyChartElementToggle}
 *      (`chart-quick-action-toggles.ts`), `hideChartSeries`/
 *      `restoreFilteredSeries` (`chart-ext-editor-actions.ts`), and
 *      {@link applyChartStylePreset} (`chart-quick-action-styles.ts`). No
 *      binding re-implements any toggle/filter/recolour logic itself.
 *
 * Scope notes (see this module's tests and the tracking notes for the
 * feature): "Chart Filters" only exposes the Series tab (show/hide a whole
 * series, PowerPoint's `c15:filteredSeries`, already round-tripped by core).
 * A "Categories" tab is NOT implemented: unlike a filtered series, a filtered
 * CATEGORY has no dedicated storage in this codebase (`chart-filtered-series.ts`'s
 * header explains PowerPoint itself only shortens every series' cached
 * points, which this codebase already reads losslessly but does not model as
 * a togglable per-category flag). "Chart Elements" omits trendline/error-bar/
 * up-down-bars visibility: those are per-series and already have their own
 * dedicated inspector panels (`ChartTrendlineOptions`/`ChartErrorBarOptions`
 * and siblings); adding them to this popover is future work, not silently
 * dropped functionality.
 *
 * @module render/chart-quick-actions
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartStylePresetDescriptor } from './chart-quick-action-styles.js';
import type { ChartQuickElementKey } from './chart-quick-action-toggles.js';
import type { InteractionBox } from './element-interaction.js';
/** One of the three floating quick-action icons. */
export type ChartQuickActionId = 'elements' | 'styles' | 'filters';
/** A floating quick-action button's on-screen position, in the caller's box coordinate space. */
export interface ChartQuickActionButtonDescriptor {
    id: ChartQuickActionId;
    labelKey: string;
    x: number;
    y: number;
    size: number;
}
/** One "Chart Elements" checklist row. */
export interface ChartQuickElementItemDescriptor {
    key: ChartQuickElementKey;
    labelKey: string;
    checked: boolean;
}
/** One "Chart Filters" series row: exactly one of `seriesIndex`/`filteredIndex` is set. */
export interface ChartQuickFilterSeriesDescriptor {
    key: string;
    name: string;
    visible: boolean;
    seriesIndex?: number;
    filteredIndex?: number;
}
export interface ChartQuickActionsDescriptor {
    buttons: ChartQuickActionButtonDescriptor[];
    elements: ChartQuickElementItemDescriptor[];
    filters: {
        visible: boolean;
        series: ChartQuickFilterSeriesDescriptor[];
    };
    styles: {
        presets: ChartStylePresetDescriptor[];
    };
}
/** Button edge length, in the same units as the caller's `selectionBox`. */
export declare const CHART_QUICK_ACTION_BUTTON_SIZE = 24;
export declare function chartElementItems(chartData: PptxChartData): ChartQuickElementItemDescriptor[];
export declare function chartFilterItems(chartData: PptxChartData): {
    visible: boolean;
    series: ChartQuickFilterSeriesDescriptor[];
};
/**
 * Build the quick-action descriptor for the currently-selected element.
 * Returns `null` when the quick actions should not render (nothing selected,
 * the selection is not a chart, or the chart has no data yet).
 */
export declare function buildChartQuickActionsDescriptor(input: {
    isChartSelected: boolean;
    chartData: PptxChartData | undefined;
    selectionBox: InteractionBox;
}): ChartQuickActionsDescriptor | null;
//# sourceMappingURL=chart-quick-actions.d.ts.map