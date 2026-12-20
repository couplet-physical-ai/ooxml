/**
 * `animation-filter-random`: resolves the `random` SMIL/ECMA-376
 * `p:animEffect/@filter` family (see `animation-filter-effects`'s module doc
 * for how this fits the rest of the filter fallback).
 *
 * Per SMIL 2.0, `random` literally means "pick one of the other known
 * transition types". This module does exactly that, against
 * {@link RANDOM_EFFECT_POOL} (a curated subset of the OTHER
 * already-implemented reveal/conceal pairs from `animation-filter-effects`).
 * The pick is derived deterministically from the animation's `targetId` (a
 * stable FNV-1a hash, see {@link fnv1aHash}) rather than `Math.random()`, so
 * replaying the SAME element's SAME animation always resolves to the SAME
 * effect (matching every other resolution in this module being a pure
 * function of the input), while different elements/instances land on
 * different picks.
 *
 * @module render/animation-filter-random
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { EffectName } from './animation-timeline-types.js';
/**
 * Resolve a `random` filter to one of {@link RANDOM_EFFECT_POOL}'s pairs. The
 * pick is a pure function of the animation's `targetId` (falling back to the
 * filter's raw token, then a constant, when a deck has no target id), so the
 * SAME element's SAME animation always resolves to the SAME effect on replay
 * (deterministic, testable) while different elements typically land on
 * different picks, matching SMIL's "pick one of the other known transition
 * types" semantics without a non-deterministic `Math.random()` call.
 */
export declare function resolveRandomEffect(anim: PptxNativeAnimation, isExit: boolean): EffectName;
//# sourceMappingURL=animation-filter-random.d.ts.map