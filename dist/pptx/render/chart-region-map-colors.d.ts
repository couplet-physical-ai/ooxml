/**
 * Colour-scale and colour-legend helpers for the regionMap chart kind.
 *
 * Split out of `chart-waterfall-map.ts` (which re-exports `sequentialColorScale`
 * / `normalizeValue`) to keep that file's two unrelated chart kinds (waterfall,
 * regionMap) each under the repo's per-file line budget.
 *
 * @module chart-region-map-colors
 */
import type { SvgRect, SvgText } from './chart-view-model.js';
/**
 * 3-stop sequential colour scale: light (#dbeafe) -> mid (#3b82f6) -> dark (#1e3a5f).
 * Mirrors `sequentialColorScale` in React's `chart-map.tsx`.
 */
export { sequentialColorScale, normalizeValue } from 'ooxml-core/chart/region-map';
export interface RegionMapColorLegendParams {
    svgWidth: number;
    legendY: number;
    minVal: number;
    maxVal: number;
    colorScale: (t: number) => string;
    attribution?: string;
    svgHeight: number;
}
/**
 * Build the colour-legend bar (banded gradient approximation), its min/max
 * value labels, and the optional attribution text, in the same order the
 * regionMap view-model draws them.
 */
export declare function buildRegionMapColorLegend(params: RegionMapColorLegendParams): Array<SvgRect | SvgText>;
//# sourceMappingURL=chart-region-map-colors.d.ts.map