/**
 * `animation-presets-extended` - the "extended" entrance/exit OOXML preset
 * ids that `animation-presets.ts`'s `PRESET_ID_TO_EFFECT` spreads in, split
 * out to keep that file under the repo's file-size guideline.
 *
 * GROUND TRUTH: the ids are COM-derived. Every `MsoAnimEffect` value was
 * added through `MainSequence.AddEffect` (entrance, then `Effect.Exit =
 * True`) and the saved `presetID` read back; a reverse pass (a deck with
 * `presetID="k"` on slide `k`, reopened and read through `Effect.EffectType`)
 * agrees. The real entrance/exit ids above 26 are 27-31, 34, 35, 37-43, 45,
 * 47-56 and 58; 32, 33, 36, 44, 46, 57 and 59-68 are not presets and are
 * deliberately absent. The previous table keyed ids 27+ by the object-model
 * enum order, which drifts from the OOXML id from 32 up.
 *
 * WHAT PLAYS: a PowerPoint-authored deck carries the preset's real behaviour
 * tree (`p:anim` / `p:animScale` / `p:animEffect` ...), and those nodes drive
 * playback directly. The names below are the static fallback for an
 * effect whose tree carries no usable behaviour, reusing the closest keyframe
 * family. Each choice with no textual overlap to the real name is listed in
 * `animation-preset-tables-consistency.test.ts`'s APPROXIMATION_ALLOWLIST.
 *
 * @module render/animation-presets-extended
 */
import type { EffectName } from './animation-timeline-types.js';
/** entr.7/15/17/24/25 plus every real entrance id from 27 up. */
export declare const EXTENDED_ENTR_PRESETS: Partial<Record<number, EffectName>>;
/**
 * exit.7/15/16/17/19/24/25 plus every real exit id from 27 up (exit.26/37
 * and the 1-23 band live in `animation-presets-exit.ts`).
 */
export declare const EXTENDED_EXIT_PRESETS: Partial<Record<number, EffectName>>;
//# sourceMappingURL=animation-presets-extended.d.ts.map