/**
 * `slide-transition-fragments-grid` - grid-based fragment builders for
 * `vortex` (dense particle dissolve + directional sweep), `honeycomb`
 * (hexagonal tile reveal) and `glitter` (diamond sparkle dissolve).
 *
 * See `slide-transition-fragments.ts` for the COM measurement these are
 * built from, and `slide-transition-fragment-types.ts` for the descriptor
 * shape. Pure; no framework or DOM imports.
 *
 * @module render/slide-transition-fragments-grid
 */
import type { FragmentedLayer } from './slide-transition-fragment-types.js';
export declare function vortexFragments(durationMs: number, direction: string | undefined, spokes: number | undefined): FragmentedLayer;
export declare function honeycombFragments(durationMs: number): FragmentedLayer;
export declare function glitterFragments(durationMs: number): FragmentedLayer;
//# sourceMappingURL=slide-transition-fragments-grid.d.ts.map