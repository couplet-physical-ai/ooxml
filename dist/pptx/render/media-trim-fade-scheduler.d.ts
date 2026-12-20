/**
 * Trim-end stop and fade in/out playback scheduling for a live media element
 * (G20). Split out of `media-playback.ts` (already at the file-size cap) to
 * keep both files under it.
 *
 * WHY this exists: `startMediaAutoplay` seeks to `trimStartMs` and calls
 * `.play()` once, but stopping at a trim END and ramping volume in/out around
 * the trim boundaries takes an ongoing scheduler (a `play` listener, a couple
 * of timers, and an animation-frame volume ramp) - logic that used to live
 * ONLY in React's `media-controller.tsx`, so trimmed/faded clips played past
 * their trim end, unfaded, in the other four bindings.
 *
 * `source.trimEndMs` mirrors `p14:trim/@end`'s own on-the-wire unit: the
 * distance, in milliseconds, from the END of the clip, NOT an absolute stop
 * time (COM-verified; see `PptxHandlerRuntimeMediaParsingUtils.ts`'s
 * `MediaExtensionData` doc). Converting it to an absolute stop needs the
 * clip's real duration, which is only known once the browser has decoded
 * metadata, so that conversion happens here, at schedule time, via a
 * `loadedmetadata` listener when `el.duration` is not yet available.
 */
export interface MediaTrimFadeSource {
    /** `p14:trim/@st`: absolute milliseconds from the clip's start. */
    trimStartMs?: number;
    /** `p14:trim/@end`: distance, in milliseconds, from the clip's END. */
    trimEndMs?: number;
    /** `p14:fade/@in`, in seconds. */
    fadeInDuration?: number;
    /** `p14:fade/@out`, in seconds. */
    fadeOutDuration?: number;
    /** The DOM-facing target volume (post `mediaPlaybackAttributes` clamp). */
    volume?: number;
    /** Return to the trim start at the end of playback. */
    rewindAfterPlaying?: boolean | undefined;
}
/**
 * Attach trim-end stop and fade in/out scheduling to a media element for as
 * long as it keeps playing. Re-arms on every `play` (a manual replay, a loop,
 * or `startMediaAutoplay`'s own `.play()` call all fire it), and applies the
 * trim-start seek + fade-in immediately when playback (re)starts.
 *
 * Returns a cleanup function that cancels any pending timer/animation frame
 * and removes the listeners; call it on unmount or before rescheduling with
 * new settings.
 */
export declare function scheduleMediaTrimAndFade(el: HTMLMediaElement, source: MediaTrimFadeSource): () => void;
//# sourceMappingURL=media-trim-fade-scheduler.d.ts.map