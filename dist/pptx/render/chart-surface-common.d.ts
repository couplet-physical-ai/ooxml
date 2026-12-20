/**
 * Shared colour ramp and view-model chrome helpers for the surface and
 * treemap chart kinds.
 *
 * Split out of `chart-surface-treemap.ts` (which re-exports `surfaceColor`)
 * to keep that file's several chart-kind builders each under the repo's
 * per-file line budget.
 *
 * @module chart-surface-common
 */
import type { ChartViewModel } from './chart-view-model.js';
/**
 * Map a normalised value t in [0..1] to a surface colour ramp (blue-green-red).
 *
 * Exported so the interactive 3D scene adapter (`surface-chart-3d-data.ts`)
 * tints its mesh with the exact same ramp as this module's flat/isometric SVG
 * fallback: one colour formula, never two to drift apart.
 */
export declare function surfaceColor(t: number): {
    r: number;
    g: number;
    b: number;
};
/** Darken an rgb triplet by a factor in [0..1]. */
export declare function darkenRgb(r: number, g: number, b: number, factor: number): string;
/** The chart-chrome fields every surface/treemap view-model leaves empty. */
export declare function emptyChrome(): Pick<ChartViewModel, 'gridlines' | 'axisLabels' | 'zeroLine' | 'categoryLabels' | 'dataLabels'>;
//# sourceMappingURL=chart-surface-common.d.ts.map