/**
 * `animation-text-style-resolve` - resolves the discrete font-style / colour /
 * size override PowerPoint's font-style emphasis effects apply to their
 * target's text: Bold Flash, Bold Reveal, Underline, Brush On Underline,
 * Font Style / Change Font Style, Change Font Size, and the font-style `p:set`
 * siblings composed alongside Wave / Grow With Color / Teeter.
 *
 * PowerPoint authors these two ways, both already parsed by core:
 *  - A `p:set` discrete (non-interpolated) assignment
 *    ({@link PptxNativeAnimation.setAnimations}, ECMA-376 S19.5.79
 *    CT_TLSetBehavior): the value snaps on once and holds until the effect's
 *    `p:cTn/@fill` says otherwise (Bold Reveal, Underline / Brush On
 *    Underline).
 *  - A generic `p:anim` ramp ({@link PptxNativeAnimation.attributeAnimations},
 *    ECMA-376 S19.5.2 CT_TLAnimateBehavior) whose `p:tavLst` stops are not
 *    numerically interpolatable for a boolean attribute (Bold Flash): only the
 *    LAST stop's value is meaningful, the same "snap at the end" reading
 *    PowerPoint itself gives a discrete `calcMode` ramp.
 *
 * Ground truth (COM `AddEffect` + raw OOXML inspection, see
 * `animation-emphasis-ground-truth-early.ts`): `style.fontWeight` (bold),
 * `style.fontStyle` (italic), `style.textDecorationUnderline` (underline),
 * `style.fontSize` (a numeric ramp: this module reads its FIRST/LAST stop
 * ratio as {@link TextStyleAnimationDescriptor.fontScale}, a relative
 * multiplier rather than an absolute size, since a shape's runs may not all
 * share the authored effect's own reference size), and `style.color` (font
 * colour, distinct from `fillcolor`/`stroke.color`, which the existing
 * `p:animClr` colour-animation path already owns).
 *
 * Deliberately does NOT model a "during" vs "after" phase distinction: the
 * hold-vs-revert decision this effect's `p:cTn/@fill` makes is already
 * computed once, correctly, by `animation-fill-repeat.ts`'s
 * `shouldHoldEndState` (the exact same rule CSS-animation steps already use
 * to decide whether their final frame persists on cleanup) and surfaced on
 * {@link import('./animation-timeline-types').TimelineStep.holdEndState}.
 * `animation-text-style-state.ts` reuses that flag rather than recomputing
 * hold/revert semantics a second time here.
 *
 * @module render/animation-text-style-resolve
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
/**
 * Framework-neutral text-style override a font-style emphasis effect applies
 * on top of its target's own authored per-run bold/italic/underline/size/
 * colour. Every binding maps this onto its own text container so it OVERRIDES
 * the runs' inline styles (the runs carry explicit inline styles of their
 * own, so plain CSS inheritance cannot reach them).
 */
export interface TextStyleAnimationDescriptor {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    /** Relative multiplier against each run's own authored font size. */
    fontScale?: number;
    color?: string;
}
/**
 * Resolve the text-style override an authored effect composes via `p:set`
 * siblings and/or a `style.fontsize`/boolean `p:anim` ramp. Returns
 * `undefined` when the effect carries none of the recognised attrs, so a
 * caller can fall back to the neutral emphasis animation exactly as before.
 */
export declare function resolveTextStyleAnimation(anim: Pick<PptxNativeAnimation, 'setAnimations' | 'attributeAnimations'>): TextStyleAnimationDescriptor | undefined;
//# sourceMappingURL=animation-text-style-resolve.d.ts.map