/**
 * `animation-presets-entrance` - OOXML entrance presetId -> effect-name table.
 * Split out of `animation-presets.ts` to keep that module under the repo's
 * file-size guideline; see `animation-presets.ts` for the composed
 * `PRESET_ID_TO_EFFECT.entr` this feeds.
 *
 * @module render/animation-presets-entrance
 */
import type { EffectName } from './animation-timeline-types.js';
/** OOXML entrance `p:cTn/@presetId` -> playback effect name. */
export declare const ENTR_PRESETS: Record<number, EffectName>;
//# sourceMappingURL=animation-presets-entrance.d.ts.map