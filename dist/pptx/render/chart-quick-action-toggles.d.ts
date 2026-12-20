/**
 * chart-quick-action-toggles.ts: the mutation half of PowerPoint's floating
 * "Chart Elements" quick-action popover (the "+" icon shown outside a
 * selected chart's top-right corner). The popover's checklist items are
 * backed by fields that already exist on {@link PptxChartData}
 * (`style.hasTitle`/`hasLegend`/`hasDataLabels`, the primary value axis'
 * `majorGridlines` via `chart-gridlines-toggle.ts`, and `PptxChartAxisFormatting`'s
 * `deleted`/`titleText`), but nothing wired an "Axes" or "Axis Titles" toggle
 * to those last two fields before this module: every binding's chart
 * inspector only ever exposed axis min/max/units, never visibility.
 *
 * {@link applyChartElementToggle} is the single dispatcher every binding's
 * quick-action checklist calls: given the item key
 * {@link ChartQuickElementKey} from the shared descriptor
 * (`chart-quick-actions.ts`) and the desired checked state, it returns a new
 * `PptxChartData`. Bindings must not special-case any of these keys
 * themselves; a new checklist item is added here once, not five times.
 *
 * @module render/chart-quick-action-toggles
 */
import type { PptxChartData, PptxChartStyle } from 'ooxml-core/pptx';
/** The checklist keys the "Chart Elements" quick-action popover exposes. */
export type ChartQuickElementKey = 'title' | 'legend' | 'gridlines' | 'dataLabels' | 'axes' | 'axisTitles';
/**
 * Set/clear `deleted` on every category/value/date axis (PowerPoint's "Axes"
 * checklist item hides the whole axis, not just its gridlines/title).
 */
export declare function chartAxesVisibilityPatch(chartData: PptxChartData, show: boolean): Partial<PptxChartData>;
/** Whether at least one axis is currently visible (not `deleted`). */
export declare function chartAxesVisibilityState(chartData: PptxChartData): boolean;
/**
 * Set/clear `titleText` on every category/value axis. Turning off blanks the
 * text (PowerPoint's own "None" removes the title box entirely, which this
 * codebase models as absent/empty `titleText`, see `chart-axis-render.ts`);
 * turning on with no existing text fills in the same placeholder PowerPoint
 * inserts ("Axis Title").
 */
export declare function chartAxisTitlesPatch(chartData: PptxChartData, show: boolean): Partial<PptxChartData>;
/** Whether at least one axis currently shows a non-empty title. */
export declare function chartAxisTitlesState(chartData: PptxChartData): boolean;
/**
 * The style patch for the "Data labels" master toggle, shared by the
 * quick-action popover and every binding's inspector checkbox. Switching
 * labels ON over a PowerPoint-authored chart must also switch a content flag
 * on: such charts carry an all-zero chart-level `c:dLbls`, and a bare
 * `hasDataLabels: true` over it would render as nothing.
 */
export declare function chartDataLabelsTogglePatch(style: PptxChartStyle | undefined, checked: boolean): Partial<PptxChartStyle>;
/**
 * Apply one "Chart Elements" checklist toggle. The single entry point every
 * binding's quick-action popover calls on click; see this module's header.
 */
export declare function applyChartElementToggle(chartData: PptxChartData, key: ChartQuickElementKey, checked: boolean): PptxChartData;
//# sourceMappingURL=chart-quick-action-toggles.d.ts.map