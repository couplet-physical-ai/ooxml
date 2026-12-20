import type { MediaPlaybackSource, MediaTrimFadeSource } from '../../index.js';
import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `media` (audio / video) elements, vanilla port of Vue's
 * `ElementMediaBox.vue`, viewer subset:
 *
 * - Playable source resolved exactly like Vue: `mediaData` (data-URL embedded
 *   by the load pipeline) first, then `mediaPath` looked up in
 *   `context.mediaDataUrls`.
 * - Video renders a native `<video controls>` (with the poster frame when one
 *   is available); audio renders a native `<audio controls>`.
 * - No playable source: the poster / thumbnail image alone (shared
 *   `getImageSrc` resolves `posterFrameData` / `posterFramePath`).
 * - Nothing at all: a graceful typed fallback box labelled "Media".
 * - Presentation-mode autoplay: when `context.presenting` is true the element
 *   starts playing right after it is appended to the DOM (matching Vue's
 *   mounted-watcher via the shared `startMediaAutoplay`), and the native
 *   transport is suppressed there, as React does (`controls={!isPresentationMode}`).
 */
/**
 * Apply the deck's playback settings and the presentation-mode play/pause state
 * to a mounted `<video>`/`<audio>`. Since the vanilla renderer rebuilds the
 * whole stage on every state change (no persistent element to `watch`), this
 * runs once right after the element is appended: start autoplay when
 * presenting, otherwise make sure a (rare, already-playing) element is paused.
 * Exported for direct testing.
 *
 * `loop` / `volume` / `playbackRate` come from the shared resolver rather than
 * being left at their defaults. Dropping `loop` is not cosmetic: a deck that
 * loops a short background clip (solution-explorer slide 2 loops a 2-second
 * video) played it once, hit the end and froze on the last frame, which reads
 * exactly like media that never started. Leaving `volume` alone was worse: a
 * deck marked `vol="0"` played at full volume.
 */
export declare function applyMediaPresentingState(el: HTMLMediaElement, presenting: boolean, playback: MediaPlaybackSource & MediaTrimFadeSource & {
    startMode?: 'auto' | 'sequence' | 'click' | undefined;
}): void;
export declare const renderMediaElement: ElementRenderer;
//# sourceMappingURL=media.d.ts.map