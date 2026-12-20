/**
 * Chart Design > Change Colors: Colorful Palettes 1-4 and Monochromatic
 * Palettes 1-13 (`Chart.ChartColor` 10..26), resolved per series exactly as
 * PowerPoint derives them (`ooxml-core/chart` `color-palettes`); the tiles
 * are the shared Chart Design gallery (`src/ui/src/chart/design-galleries`).
 *
 * A pick writes each series' colour explicitly, as PowerPoint does
 * (`c:ser/c:spPr/a:solidFill`); the core save path rewrites an existing
 * series fill only when `series.color` is set, so clearing the colour (as
 * `applyChartStylePreset` does) would leave the old fill in the saved file.
 * It also clears per-point / marker fill overrides and records the palette on
 * `colorPalette` / `colorMethod`, which core writes to the chart's
 * `chartColorStyle` part. That part is written as resolved `a:srgbClr`
 * entries without PowerPoint's `cs:variation` list (the core writer's model),
 * and `withinLinearReversed` is stored as its resolved per-series list.
 * Charts with `varyColors` (pie, doughnut) take the palette per category.
 *
 * @module render/ribbon-galleries/chart-colors-gallery
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import { type ChartColorPalette } from 'ooxml-core/chart';
import type { RibbonGalleryModule } from './gallery-module.js';
import type { RibbonGalleryContext } from './gallery-types.js';
/** `chartData` recoloured with `palette` under the deck's colour scheme. */
export declare function applyChartColorPalette(chartData: PptxChartData, palette: ChartColorPalette, ctx: RibbonGalleryContext): PptxChartData;
export declare const CHART_COLORS_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=chart-colors-gallery.d.ts.map