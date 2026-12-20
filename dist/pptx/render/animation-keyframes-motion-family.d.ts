/**
 * `animation-keyframes-motion-family` - CSS `@keyframes` definitions for the
 * translate-driven entrance and exit effects added to close the OOXML
 * entrance/exit preset catalogue gap (Boomerang, Credits, Float Up/Down,
 * Glide, Curve Up/Down, Drop, Compress). Split out of `animation-keyframes`
 * to keep that file under the repo's file-size guideline; see
 * `animation-keyframes-rotation-family`'s module doc for the same
 * confidence caveat about how these preset IDs were matched.
 *
 * @module render/animation-keyframes-motion-family
 */
export type MotionFamilyEffectNameKeys = 'boomerangIn' | 'boomerangOut' | 'creditsIn' | 'creditsOut' | 'floatUpIn' | 'floatDownOut' | 'glideIn' | 'glideOut' | 'curveUpIn' | 'curveDownOut' | 'dropIn' | 'dropOut' | 'compressIn';
export declare const MOTION_FAMILY_KEYFRAME_DEFINITIONS: Record<MotionFamilyEffectNameKeys, string>;
//# sourceMappingURL=animation-keyframes-motion-family.d.ts.map