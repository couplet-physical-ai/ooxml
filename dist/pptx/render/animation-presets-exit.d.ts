/**
 * `animation-presets-exit` - OOXML exit presetId -> effect-name table. Split
 * out of `animation-presets.ts` to keep that module under the repo's
 * file-size guideline; see `animation-presets.ts` for the composed
 * `PRESET_ID_TO_EFFECT.exit` this feeds.
 *
 * @module render/animation-presets-exit
 */
import type { EffectName } from './animation-timeline-types.js';
/** OOXML exit `p:cTn/@presetId` -> playback effect name. */
export declare const EXIT_PRESETS: Record<number, EffectName>;
//# sourceMappingURL=animation-presets-exit.d.ts.map