/**
 * `slide-transition-fragments-radial` - radial wedge-shard fragment builders
 * for `shred` and `fracture`.
 *
 * Both were measured via COM `CreateVideo` as a burst of triangular shards
 * radiating outward from the slide's centre - a pinwheel of many thin,
 * regular wedges for `shred` (`p14:shred/@pattern`: many for `strip`, fewer
 * and wider for `rectangle`), a handful of large, irregular shards for
 * `fracture`. Both reuse the same wedge-fan builder with different counts
 * and regularity.
 *
 * @module render/slide-transition-fragments-radial
 */
import type { FragmentedLayer } from './slide-transition-fragment-types.js';
/**
 * Shred: `pattern="rectangle"` (`p14:shred/@pattern`) reads as fewer, wider
 * wedges in real PowerPoint than the default `strip` pattern's many thin
 * pinwheel blades - capped at 20 strips / 10 rectangles.
 */
export declare function shredFragments(durationMs: number, pattern: string | undefined): FragmentedLayer;
/** Fracture: 9 large, irregular shards, matching the measured "crack" look. */
export declare function fractureFragments(durationMs: number): FragmentedLayer;
//# sourceMappingURL=slide-transition-fragments-radial.d.ts.map