import type { PlaybackContext } from './animation-playback-engine.js';
import type { TimelineClickGroup } from './animation-timeline-types.js';
/** Drop old held sets when the owning show/slide resets its timers. */
export declare function resetOpacitySetPlayback(timers: number[]): void;
/** Seek settles even a delayed fixed set before cancelling its timers. */
export declare function finishOpacitySetSteps(group: TimelineClickGroup, ctx: PlaybackContext): void;
/** Apply fixed values at their authored starts and restore the surviving prior set. */
export declare function applyOpacitySetSteps(group: TimelineClickGroup, ctx: PlaybackContext): void;
//# sourceMappingURL=animation-opacity-playback.d.ts.map