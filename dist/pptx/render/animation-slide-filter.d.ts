/**
 * `animation-slide-filter`: the `slide(<fromEdge>)` `p:animEffect` filter as
 * the element's content sliding in through a fixed window.
 *
 * Ground truth (PowerPoint 365, a COM-authored Wipe whose `@filter` was
 * rewritten to `slide(fromLeft)` / `slide(fromBottom)` by hand, then
 * `Presentation.CreateVideo` at 62.5 fps on a 200x200 rectangle carrying
 * text): the content itself translates in from the named edge, clipped to a
 * window fixed on the slide. The window is the box plus a soft ramp about
 * 14% of the box extent wide that lies OUTSIDE the box on the entry side, so
 * the content starts fully inside that ramp (translated by 114%) and ends at
 * rest. Progress is linear. The exit plays the same slide time-reversed: the
 * content leaves through the edge it names.
 *
 * `cover`, `uncover`, `push` and `pull` are NOT animated by PowerPoint at
 * all (same capture method): the entrance appears at the effect's start and
 * the exit vanishes at its end, which the `cutIn`/`cutOut` keyframes already
 * play (see `animation-filter-effects`).
 *
 * The window is a gradient mask sized 3x the box on the travel axis; its
 * `mask-position` moves opposite to the `transform` so the window stays put
 * on the slide while the content moves. Both animate linearly between two
 * keyframes, so they stay in lockstep under any timing function.
 *
 * @module render/animation-slide-filter
 */
/** The edge the content enters through (the `slide(from*)` subtype). */
export type SlideFromEdge = 'Left' | 'Right' | 'Top' | 'Bottom';
/** Soft ramp width outside the box, as a fraction of the box extent. */
export declare const SLIDE_FEATHER = 0.14;
/** Every slide keyframe name, by class and edge. */
export type SlideFilterEffectName = `slideIn${SlideFromEdge}` | `slideOut${SlideFromEdge}`;
/** The slide effect for a filter subtype token (bottom edge when absent/unknown). */
export declare function slideFilterEffectName(subtype: string | undefined, isExit: boolean): SlideFilterEffectName;
interface SlideFrame {
    transform: string;
    maskImage: string;
    maskSize: string;
    maskPosition: string;
}
/**
 * The transform + window mask at linear progress `p` (0 = content fully
 * outside the window, 1 = at rest) for content entering through `edge`.
 *
 * Derivation (for `Left`, box width `W`, window `[-F W, W]` on the slide,
 * mask image `3W` wide with the window at image `[W, (2 + F) W]`): the
 * content translates by `T = -(1 + F) W (1 - p)`, so the image offset that
 * keeps the window fixed is `o = -(1 + F) W p`, a `mask-position` of
 * `p (1 + F) / 2` of the `2W` free travel. `Right`/`Bottom` mirror it.
 */
export declare function slideFrameAt(edge: SlideFromEdge, progress: number): SlideFrame;
/** CamelCase inline-style map for a slide entrance's HIDDEN state. */
export declare function slideInitialStyle(edge: SlideFromEdge): Record<string, string | number>;
/** The entrance edge a `slideIn*` effect name encodes, or `undefined`. */
export declare function slideEntranceEdge(effect: string): SlideFromEdge | undefined;
/** Static `@keyframes` for every slide edge, entrance and exit. */
export declare const SLIDE_FILTER_KEYFRAME_DEFINITIONS: Record<SlideFilterEffectName, string>;
export {};
//# sourceMappingURL=animation-slide-filter.d.ts.map