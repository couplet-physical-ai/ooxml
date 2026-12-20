/**
 * `animation-keyframes-exit-shapes`: CSS `@keyframes` definitions for the
 * Box / Checkerboard / Blinds / Wheel / Random Bars / Diamond / Plus / Wedge
 * EXIT effects. Split out of `animation-keyframes` to keep that module under
 * the repo's file-size cap.
 *
 * Every preset id here was confirmed via COM automation (`AddEffect` +
 * `Effect.Exit = True` + raw OOXML inspection on retail PowerPoint) to reuse
 * the SAME numeric presetID as its entrance form, mirroring the
 * already-documented Bounce/Rise Up/Circle pattern (see
 * `animation-presets.ts`). Each keyframe below reuses the exact mask or
 * transform technique already shipped for that effect's entrance keyframe in
 * `animation-keyframes.ts`, just played in reverse (shown -> hidden) so the
 * reveal closes instead of opening.
 *
 * @module render/animation-keyframes-exit-shapes
 */
/** The subset of {@link EffectName} whose `@keyframes` live in this module. */
export type ExitShapeEffectName = 'boxOut' | 'circleOut' | 'checkerboardOut' | 'blindsOut' | 'wheelOut' | 'randomBarsOut' | 'diamondOut' | 'plusOut' | 'boxOutFromCenter' | 'circleOutFromCenter' | 'diamondOutFromCenter' | 'plusOutFromCenter' | 'wedgeOut' | 'peekOut' | 'peekOutDown' | 'splitOut';
export declare const EXIT_SHAPE_KEYFRAME_DEFINITIONS: Record<ExitShapeEffectName, string>;
//# sourceMappingURL=animation-keyframes-exit-shapes.d.ts.map