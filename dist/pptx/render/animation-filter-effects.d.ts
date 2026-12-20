/**
 * `animation-filter-effects`: resolves a `p:animEffect/@filter` descriptor
 * (parsed onto {@link PptxNativeAnimation.effectFilter}) to an {@link EffectName}
 * and, for the directional families, a synthesised numeric `presetSubtype`.
 *
 * `presetId`/`presetClass` remain the PRIMARY effect selector (see
 * `resolveEffect` in `animation-timeline-helpers`); this module is consulted
 * only as the FALLBACK, when no preset-table entry matches (an absent or
 * unrecognised `presetId` - the situation a deck authored by a tool other
 * than PowerPoint is in, since it may emit only the filter string).
 *
 * Every mapped family reuses machinery that already exists for preset-driven
 * playback:
 *  - `wipe` / `barn` reuse the exact same directional mask-reveal engine
 *    (`buildDirectionalKeyframe`, `WIPE_SUBTYPE_TO_EDGE`,
 *    `SPLIT_SUBTYPE_TO_VARIANT`) that a preset-driven Wipe/Split effect uses,
 *    via the token->presetSubtype maps in `animation-presets`.
 *  - `checkerboard` / `blinds` / `box` / `circle` / `wheel` / `dissolve` /
 *    `fade` / `zoom` / `randombar` reuse the existing static `@keyframes`
 *    (`checkerboardIn`, `blindsIn`, `boxIn`, `circleIn`, `wheelIn`,
 *    `dissolveIn`/`Out`, `fadeIn`/`Out`, `zoomIn`/`Out`, `randomBarsIn`) built
 *    for the SAME preset families in `animation-keyframes`.
 *  - `slide` plays its own content-through-a-window keyframes
 *    (`animation-slide-filter`), derived from CreateVideo frames of a
 *    hand-authored `slide(fromLeft)`/`slide(fromBottom)` effect.
 *  - `cover` / `uncover` / `push` / `pull` are not animated by PowerPoint at
 *    all (the same CreateVideo method): the entrance appears at its start and
 *    the exit vanishes at its end, so they resolve to `cutIn` / `cutOut`.
 *  - `strips` resolves to the diagonal corner-to-corner sweep in
 *    `animation-strips-reveal` (one keyframe per travel direction), the same
 *    keyframes a preset-driven Strips effect (`presetID` 18) plays.
 *  - `diamond` / `plus` reuse the box/circle mask-SIZE technique
 *    (`diamondOut` / `plusOut` in `animation-mask-reveal`): a fixed mask
 *    shape whose `mask-size` animates 0 -> full.
 *  - `wedge` plays the two-sided angular sweep in `animation-wedge-reveal`
 *    (the same keyframes as the Wedge preset, `presetID` 20).
 *  - `comb` reuses `randomBarsIn`: both are an alternating-strip reveal of
 *    the same shape family as `randombar`/`checkerboard`, and PowerPoint's
 *    only structural difference (ordered teeth vs. random bars) is not worth
 *    a second bespoke keyframe.
 *  - `cut` is a new, genuinely distinct pair of keyframes (`cutIn`/`cutOut`)
 *    that jump the element to its end state almost immediately rather than
 *    animating gradually over the effect's duration, matching a SMIL `cut`
 *    filter's "instant swap" semantics.
 *  - `pixelate` defaults to the SAME `cutIn`/`cutOut` snap-to-end-state
 *    keyframes `cut` uses (see {@link PIXELATE_SNAP_EFFECT}): COM
 *    `CreateVideo` frame-diffing shows PowerPoint 2016 performs no animation
 *    at all for this filter value, so matching PowerPoint's default means
 *    matching `cut`'s instant swap, not animating something PowerPoint
 *    itself does not. A genuinely blocky mosaic grid, built from a small
 *    fixed set of self-contained SVG `<filter>` data-URIs stepped through
 *    discrete `@keyframes` stops (see `animation-pixelate-filter`; each
 *    visible cell shows the element's own real content at that position, not
 *    a canvas rasterisation), remains available as an explicit opt-in via
 *    {@link resolveFilterEffect}'s `pixelateMosaic` parameter, for a viewer
 *    that would rather show something animating than PowerPoint's own
 *    (rather anticlimactic) instant swap.
 *  - `stretch` carries the same `fromLeft`/`fromRight`/`fromTop`/`fromBottom`
 *    direction tokens as `slide` (SMIL 2.0 Transition Effects), so it reuses
 *    {@link SLIDE_TOKEN_TO_SUFFIX} for the edge lookup (see
 *    {@link resolveStretchEffect}), but resolves to a NEW pair of static
 *    keyframes (`stretchIn*`/`stretchOut*`) rather than Fly's translate: a
 *    directional non-uniform `scaleX`/`scaleY` pinned to the named edge via
 *    `transform-origin`, standing in for SMIL's "elastic bar" stretch.
 *  - `newsflash` has no subtype and is a new, genuinely distinct pair of
 *    keyframes (`newsflashIn`/`newsflashOut`): a spin-and-zoom from/to a
 *    near-zero point, approximating PowerPoint's own Newsflash effect.
 *  - `random` per SMIL 2.0 literally means "pick one of the other known
 *    transition types"; {@link resolveRandomEffect} (in the sibling
 *    `animation-filter-random` module, split out to keep this file under the
 *    repo's file-size guideline) does exactly that, deterministically, from
 *    the animation's `targetId` rather than `Math.random()`.
 *
 * `image` has NO cheap CSS equivalent given this engine's one-element
 * mask/keyframe architecture and is intentionally left out of
 * {@link FILTER_FAMILY_EFFECT}: `resolveEffect` returning `undefined` for it
 * lets the timeline builder's existing unmapped-preset safety net
 * (`fallbackEffectForClass`) substitute the neutral `fadeIn`/`fadeOut`, so the
 * effect is never silently dropped. See {@link GENERIC_FALLBACK_FILTER_FAMILIES}
 * for why: `image` substitutes a second AUTHORED image mid-transition that the
 * OOXML `p:animEffect` filter payload never carries, so there is nothing to
 * substitute. (`pixelate` used to live in this same fallback bucket for the
 * same architectural reason - "rasterising content is a canvas operation" -
 * until `animation-pixelate-filter` showed a real SVG-filter mosaic fits the
 * architecture after all; see `pixelate` above.)
 *
 * @module render/animation-filter-effects
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { EffectName } from './animation-timeline-types.js';
/**
 * Recognised ECMA-376 filter families with no bespoke mapping here. Each one
 * falls through `resolveEffect` (returns `undefined`) to the timeline
 * builder's generic entrance/exit fade safety net rather than being dropped.
 * Exported so the shared test suite can assert every one of them actually
 * reaches that fallback, and so this list is the single place documenting
 * "known but approximated as fade". See the module doc for why `image`
 * specifically has no cheap CSS equivalent in this architecture.
 */
export declare const GENERIC_FALLBACK_FILTER_FAMILIES: readonly string[];
/**
 * Resolve the fallback {@link EffectName} for a native animation's parsed
 * `@filter`, or `undefined` when the family is unrecognised/unmapped (the
 * caller's own generic fade safety net takes over in that case).
 *
 * @param pixelateMosaic - Opt-in override for the `pixelate` family only:
 *   `true` plays the blocky mosaic reveal this renderer can build; omitted or
 *   `false` (the default, matching PowerPoint's own behaviour) snaps the
 *   element to its end state instead, via the same `cutIn`/`cutOut` keyframes
 *   the `cut` filter family uses. See {@link PIXELATE_SNAP_EFFECT}.
 */
export declare function resolveFilterEffect(anim: PptxNativeAnimation, pixelateMosaic?: boolean): EffectName | undefined;
/**
 * Resolve the numeric `presetSubtype` to feed
 * {@link import('./animation-directional').buildDirectionalKeyframe}: the
 * animation's own `presetSubtype` when present (real preset data always
 * wins), otherwise a value synthesised from the filter's subtype token for
 * the two directional families (`wipe`, `barn`) that have one. Every other
 * family (Strips carries its direction in its own effect name) returns
 * `undefined`, matching `undefined`'s
 * existing meaning of "use the non-directional static effect".
 */
export declare function resolveFilterPresetSubtype(anim: PptxNativeAnimation): number | undefined;
//# sourceMappingURL=animation-filter-effects.d.ts.map