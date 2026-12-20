/**
 * `animation-presets` - OOXML preset-id -> effect-name lookup tables for the
 * native-animation timeline. Pure data, framework-free.
 *
 * The entrance/exit/emphasis tables and the presetSubtype direction/variant
 * tables each live in their own module (kept under the repo's file-size
 * guideline); this module composes them into the single
 * {@link PRESET_ID_TO_EFFECT} map and re-exports everything else, so every
 * existing import of `./animation-presets` keeps working unchanged.
 *
 * @module render/animation-presets
 */
import type { EffectName } from './animation-timeline-types.js';
export { EMPH_FILTER_PRESETS, emphasisFilterKeyframeCss } from './animation-presets-emphasis.js';
export { BARN_FILTER_TOKEN_TO_SUBTYPE, FLY_SUBTYPE_TO_EDGE, redirectExitShapeByDirection, redirectMaskEffectByFilterSubtype, resolveAnimationWheelSpokeCount, SPLIT_SUBTYPE_TO_VARIANT, WIPE_FILTER_TOKEN_TO_SUBTYPE, WIPE_SUBTYPE_TO_EDGE, } from './animation-presets-subtypes.js';
export type { BlindsDirection, CheckerboardDirection, FlyEdge, RandomBarsDirection, SplitVariant, } from './animation-presets-subtypes.js';
interface PresetIdMap {
    entr: Record<number, EffectName>;
    exit: Record<number, EffectName>;
    emph: Record<number, EffectName>;
}
export declare const PRESET_ID_TO_EFFECT: PresetIdMap;
//# sourceMappingURL=animation-presets.d.ts.map