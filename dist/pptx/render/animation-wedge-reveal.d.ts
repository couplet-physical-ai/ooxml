/**
 * `animation-wedge-reveal`: the Wedge entrance/exit (`presetID` 20,
 * `p:animEffect filter="wedge"`) as a two-sided angular sweep.
 *
 * Ground truth (PowerPoint 365, COM `AddEffect(msoAnimEffectWedge)` then
 * `Presentation.CreateVideo` at 62.5 fps, frame-diffed on a 200x200 red
 * rectangle): the entrance opens two wedges from 12 o'clock about the box
 * centre, one sweeping clockwise and one anticlockwise, until they meet at
 * 6 o'clock. The half-alpha edge advances linearly with the effect's
 * progress and is feathered over about 24 degrees. The exit is NOT the
 * entrance reversed: the HIDDEN region is the same pair of wedges opening
 * from 12 o'clock, so the last visible sliver closes at 6 o'clock.
 *
 * A conic gradient's angle is not interpolable in CSS, so each keyframe block
 * steps through {@link WEDGE_STEPS} discrete stops (the same technique
 * `animation-pixelate-filter` uses), about one change per frame for a
 * default-length effect.
 *
 * @module render/animation-wedge-reveal
 */
/** Feather width, as a fraction of the 180-degree half-turn. */
export declare const WEDGE_BAND = 0.133;
/** Discrete keyframe stops per wedge keyframe block. */
export declare const WEDGE_STEPS = 40;
/** Half-alpha edge angle (0-180 degrees from 12 o'clock) at linear progress `p`. */
export declare function wedgeEdgeAngle(progress: number): number;
/** Kebab-case declarations for the Wedge mask at linear progress `p` (0-1). */
export declare function wedgeDecl(progress: number, isExit: boolean): string;
/** CamelCase inline-style map for a Wedge entrance's HIDDEN state. */
export declare function wedgeInitialStyle(): Record<string, string | number>;
/** Static `@keyframes` for the Wedge entrance and exit. */
export declare const WEDGE_KEYFRAME_DEFINITIONS: Readonly<Record<'wedgeIn' | 'wedgeOut', string>>;
//# sourceMappingURL=animation-wedge-reveal.d.ts.map