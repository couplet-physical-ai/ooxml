import type { PptxSlide } from 'ooxml-core/pptx';
import { type MediaArrayBufferSource } from './media-element-source.js';
/**
 * Build a deck's media URL map, the one every binding's load pipeline uses:
 * each media element's playable source (Blob URL, poster data URL, or a linked
 * element's own URL), plus a Blob URL for every embedded transition and
 * animation sound (`p:stSnd`), which backs no media element. The slide show
 * and presenter view play sounds only from this map, so a binding that built
 * it by hand and skipped the sounds played none.
 *
 * Linked sounds get no entry: `collectAnimationSoundPaths` leaves them out,
 * and `playDeckSound` plays their URL only once linked content is allowed.
 * Media elements with no playable source are marked `mediaMissing`. Each Blob
 * URL created is pushed onto `blobUrls`, which the caller revokes.
 */
export declare function resolveMediaUrls(handler: MediaArrayBufferSource, slides: readonly PptxSlide[], blobUrls: string[]): Promise<Map<string, string>>;
//# sourceMappingURL=resolve-media-urls.d.ts.map