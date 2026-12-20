import type { PptxChartData } from 'ooxml-core/pptx';
import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `chart` elements: the flat SVG below, upgraded to the shared
 * `<pptx-three-view>` 3D scene when the host opted this raw `c:chartType`
 * into 3D (`PptxViewerOptions.barChart3D` / `lineChart3D` / `areaChart3D` /
 * `pieChart3D` / `surfaceChart3D`; `resolveChartThreeViewSpec` decides). The
 * SVG becomes the element's slotted fallback, and a 3D mark's click/drag
 * feeds the SAME `onChartPartSelect` / `onChartPointChange` path as a 2D one.
 */
export declare const renderChartElement: ElementRenderer;
/**
 * The flat SVG chart renderer: an inline SVG built from the shared
 * `buildChartViewModel` engine (`pptx-viewer-shared`), projected to DOM by
 * `renderChartViewModelSvg`. Covers every kind the shared engine builds:
 *
 *   - bar / column (clustered, stacked, percentStacked), line / line3D,
 *     area / area3D, scatter, bubble, pie / doughnut / pie3D / ofPie, radar,
 *     including secondary / log / display-unit value axes plus trendline /
 *     error-bar / axis-title / data-table overlays
 *   - combo, stock, surface, treemap, waterfall, regionMap, funnel, sunburst,
 *     histogram, boxWhisker (sibling shared modules)
 *
 * Unsupported chart types and charts without series data render a labelled
 * placeholder box, mirroring Vue's `ChartRenderer.vue` fallback.
 *
 * Series colours resolve exactly like the Vue binding: an explicit parsed
 * `chartData.colorPalette` wins, otherwise the style-id-aware palette
 * (`getChartStylePalette`), threaded into the shared engine as `colorPalette`.
 *
 * Exported so the 3D path above can build it as the scene's fallback.
 */
export declare const renderChartSvgElement: ElementRenderer;
/**
 * Resolve the colour palette for a chart: the shared `resolveChartPalette`
 * (the parsed colour-style palette, else the chart style over the deck theme).
 */
export declare function resolveChartPalette(chartData: PptxChartData): string[];
//# sourceMappingURL=chart.d.ts.map