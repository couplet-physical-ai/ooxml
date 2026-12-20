/**
 * `animation-circle-iris`: the Circle EXIT (`presetID` 6,
 * `p:animEffect filter="circle(in)" transition="out"`) as an iris closing on
 * the box centre.
 *
 * Ground truth (PowerPoint 365, COM `AddEffect(msoAnimEffectCircle)` +
 * `Effect.Exit = True`, `Presentation.CreateVideo` at 62.5 fps on a 200x200
 * red rectangle): the visible region is a feathered circle whose half-alpha
 * radius starts just outside the box corners and shrinks linearly to the
 * centre (half the half-diagonal at 50% progress), with a soft edge about
 * 1/8 of the half-diagonal wide. The radius is measured in the box's own
 * inscribed-ellipse frame, so a non-square box closes as an ellipse.
 *
 * A gradient's stop positions do not interpolate in CSS, so the keyframe
 * block steps through discrete stops, like `animation-wedge-reveal`.
 *
 * @module render/animation-circle-iris
 */
/** Soft edge width, as a fraction of the half-diagonal. */
export declare const IRIS_BAND = 0.127;
/** Half-alpha radius, as a fraction of the half-diagonal, at exit progress `p`. */
export declare function irisRadiusAt(progress: number): number;
/** Kebab-case mask declarations for the closing iris at exit progress `p` (0-1). */
export declare function irisDecl(progress: number): string;
/** Static `@keyframes pptx-circleOut`. */
export declare const CIRCLE_OUT_KEYFRAMES: string;
//# sourceMappingURL=animation-circle-iris.d.ts.map