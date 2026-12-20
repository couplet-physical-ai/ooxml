import type { PlaybackContext } from './animation-playback-engine.js';
import type { TimelineClickGroup } from './animation-timeline-types.js';
/**
 * Apply a click-group's steps onto the element-state map: fire sound / media
 * commands, set each step's initial visibility + CSS animation, then schedule
 * cleanup timers to clear the animation (and hide exits) once each step ends.
 *
 * An `onStopAudio`-gated step also gets a real `ended` listener wired via
 * `wireMediaEndedSteps` (`animation-media-end-gating`), which corrects the
 * fallback estimate below once the actual media element finishes; the
 * fallback still fires unconditionally, so no-real-media contexts
 * (export/headless) are unaffected.
 */
export declare function applyAnimationGroupSteps(group: TimelineClickGroup, ctx: PlaybackContext): void;
//# sourceMappingURL=animation-playback-steps.d.ts.map