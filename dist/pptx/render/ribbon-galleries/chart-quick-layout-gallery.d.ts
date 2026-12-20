/**
 * Chart Design > Quick Layout: Layout 1-11, each a set of chart elements
 * switched on or off together (`ooxml-core/chart` `quick-layouts`, measured via
 * COM on a column chart; the tiles are the shared Chart Design gallery,
 * `src/ui/src/chart/design-galleries`). `chart/edit` `applyChartQuickLayout`
 * is the same layout over a `ChartSpace`; this module maps it onto
 * `PptxChartData`. A pick toggles the matching `PptxChartData` fields
 * through the same helpers the "Chart Elements" quick action uses; gap width
 * and overlap only apply to bar / column charts. Line and area charts take the
 * same element set (PowerPoint's own line layouts are not separately
 * measured).
 *
 * @module render/ribbon-galleries/chart-quick-layout-gallery
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import { type ChartQuickLayout } from 'ooxml-core/chart';
import type { RibbonGalleryModule } from './gallery-module.js';
/** `chartData` with Quick Layout `layout` applied. */
export declare function applyChartQuickLayout(chartData: PptxChartData, layout: ChartQuickLayout): PptxChartData;
export declare const CHART_QUICK_LAYOUT_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=chart-quick-layout-gallery.d.ts.map