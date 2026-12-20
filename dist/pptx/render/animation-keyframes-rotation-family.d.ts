/**
 * `animation-keyframes-rotation-family` - CSS `@keyframes` definitions for the
 * rotation/spin-driven entrance and exit effects added to close the OOXML
 * entrance/exit preset catalogue gap (Spiral In/Out, Pinwheel, Whip, Rotate,
 * Center Revolve, Light Speed, Flip, Fold, Unfold, and the exit-side
 * `spinnerOut` that pairs with the existing `spinnerIn`).
 *
 * Every one of these plays a shape whose OOXML identity is either
 * COM-confirmed by numeric presetID (`animation-preset-ground-truth.ts`) or
 * matched by NAME against the already-COM-verified authoring/catalog tables;
 * see the module doc on `EffectName` in `animation-timeline-types.ts` for what
 * that means for confidence. Each is a genuinely new visual (not a reuse of an
 * existing keyframe), split out of `animation-keyframes` to keep that file
 * under the repo's file-size guideline.
 *
 * @module render/animation-keyframes-rotation-family
 */
export type RotationFamilyEffectNameKeys = 'spiralIn' | 'spiralOut' | 'pinwheelIn' | 'pinwheelOut' | 'whipIn' | 'whipOut' | 'rotateIn' | 'rotateOut' | 'centerRevolveIn' | 'centerRevolveOut' | 'spinnerOut' | 'lightSpeedIn' | 'lightSpeedOut' | 'flipIn' | 'flipOut' | 'foldIn' | 'foldOut' | 'unfoldIn' | 'unfoldOut';
export declare const ROTATION_FAMILY_KEYFRAME_DEFINITIONS: Record<RotationFamilyEffectNameKeys, string>;
//# sourceMappingURL=animation-keyframes-rotation-family.d.ts.map