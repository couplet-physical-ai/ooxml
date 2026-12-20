/**
 * Chart Design > Chart Styles: the curated recolour presets the on-canvas
 * chart quick actions already offer (`chart-quick-action-styles.ts`), as a
 * ribbon gallery. A pick is `applyChartStylePreset`, then each series' new
 * palette colour is pinned on `series.color` as well: the core save path only
 * rewrites an existing `c:ser/c:spPr` fill when `series.color` is set, so
 * without it the saved file would keep the pre-pick colours. The tiles and
 * their data are the shared Chart Design gallery (`src/ui/src/chart/design-galleries`).
 *
 * @module render/ribbon-galleries/chart-styles-gallery
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
/** A preset applied, with its palette pinned per series so it survives a save. */
export declare function applyChartStyleGalleryPreset(chartData: PptxChartData, presetId: string): PptxChartData | null;
export declare const CHART_STYLES_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=chart-styles-gallery.d.ts.map