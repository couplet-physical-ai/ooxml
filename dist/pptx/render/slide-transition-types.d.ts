/**
 * `slide-transition-types`  -  pure types, direction/orientation resolution, and
 * shared constants backing the slide-transition CSS resolver.
 *
 * Split out of `slide-transition-css` to keep every source file within the
 * project's per-file LOC budget; everything here is framework-agnostic and pure.
 *
 * NOTE  -  distinct from element animation (`animation-css`): those drive
 * individual element entrance/emphasis/exit effects with `pptx-vue-*`
 * keyframes; slide transitions drive slide-to-slide swaps with the
 * `pptx-tr-*` keyframe family in `slide-transition-keyframes`. The two prefix
 * namespaces never collide.
 *
 * Per-binding duration policy (default duration + minimum floor) deliberately
 * differs between bindings (Vue: 1000ms default, no floor; Angular: 320ms
 * default, 120ms floor), so the duration *constants and resolvers* live in each
 * binding rather than here. The {@link DEFAULT_TRANSITION_DURATION_MS} exported
 * here is the React/Vue default consumed by `resolveSlideTransition`.
 *
 * @module render/slide-transition-types
 */
import type { PptxTransitionType } from 'ooxml-core/pptx';
/** Resolved CSS `animation` shorthands for the two transition layers. */
export interface SlideTransitionAnimations {
    /** CSS `animation` value for the outgoing (old) slide layer, or `'none'`. */
    outgoing: string;
    /** CSS `animation` value for the incoming (new) slide layer, or `'none'`. */
    incoming: string;
    /** Whether the outgoing layer should render above the incoming layer. */
    outgoingOnTop: boolean;
}
/** The four cardinal directions a transition can resolve to. */
export type ResolvedDirection = 'left' | 'right' | 'up' | 'down';
/** Cardinal directions plus the four diagonals (for cover/uncover/strips). */
export type ResolvedDirection8 = ResolvedDirection | 'lu' | 'ld' | 'ru' | 'rd';
/** Map an OOXML `dir` token (`l`/`r`/`u`/`d`) to a cardinal direction. */
export declare function resolveDirection(direction: string | undefined, defaultDir: ResolvedDirection): ResolvedDirection;
/** Map an OOXML `dir` token to a cardinal **or diagonal** direction. */
export declare function resolveDirection8(direction: string | undefined, defaultDir: ResolvedDirection): ResolvedDirection8;
/** Resolve an orientation from the `orient` or `direction` attribute. */
export declare function resolveOrientation(direction: string | undefined, orient: string | undefined): 'horz' | 'vert';
/** Transition types eligible for `random` selection (kept deterministic-light). */
export declare const RANDOM_ELIGIBLE_TYPES: readonly PptxTransitionType[];
/** No-animation sentinel  -  used for `none`/`cut` (instant slide swap). */
export declare const INSTANT: SlideTransitionAnimations;
/**
 * Default transition duration (ms) when the transition omits `durationMs`. This
 * is the React/Vue default consumed by `resolveSlideTransition`. The Angular
 * binding uses its own (smaller, floored) duration policy.
 */
export declare const DEFAULT_TRANSITION_DURATION_MS = 1000;
/**
 * Default Morph duration (ms) for a transition that declares NEITHER an
 * explicit `p14:dur` (which lands in `durationMs` and always wins) NOR a legacy
 * `spd` speed (see {@link TRANSITION_SPEED_DURATION_MS}).
 *
 * A Morph that declares nothing carries no duration hint at all, and desktop
 * PowerPoint then plays it at its own 0.5s fallback (the Duration box shows
 * 0.50 for such slides and the transition measures at half a second); the
 * previous 1.0s/2.0s defaults made those decks play at double PowerPoint
 * speed.
 */
export declare const DEFAULT_MORPH_DURATION_MS = 500;
/**
 * Duration (ms) for each legacy `p:transition/@spd` speed.
 *
 * Measured against PowerPoint itself: the issue #131 deck's morph slides carry
 * `spd="slow"` and no `p14:dur`, and PowerPoint reports
 * `SlideShowTransition.Duration = 1.0`. Re-authoring that attribute and
 * re-reading it through COM gives fast=0.5s, med=0.75s, slow=1.0s - and the
 * same values for Morph as for every other effect, contradicting the earlier
 * assumption that Morph ignores `spd`.
 */
export declare const TRANSITION_SPEED_DURATION_MS: Readonly<Record<string, number>>;
/** Easing applied to every transition animation. */
export declare const EASE = "ease-in-out";
/**
 * `p:wheel/@spokes` (CT_WheelTransition): PowerPoint's Wheel dialog offers
 * exactly these five spoke counts. Any other authored value (or absence, the
 * schema default) snaps to the nearest one so the keyframe lookup always
 * resolves to a real `pptx-tr-wheel-in-N` block.
 */
export declare const WHEEL_SPOKE_COUNTS: readonly number[];
/** Resolve an authored `spokes` count to the nearest PowerPoint-offered value. */
export declare function resolveWheelSpokeCount(spokes: number | undefined): number;
//# sourceMappingURL=slide-transition-types.d.ts.map