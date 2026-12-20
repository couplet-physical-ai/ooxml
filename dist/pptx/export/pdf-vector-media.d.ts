import type { PdfImageResource } from 'ooxml-core/pdf/write';
type VideoState = Pick<HTMLVideoElement, 'poster' | 'readyState' | 'paused' | 'played' | 'currentTime' | 'getAttribute'>;
/** The poster the video is showing, or `undefined` when it shows a frame (or has no poster). */
export declare function shownVideoPoster(video: VideoState): string | undefined;
/**
 * Load the picture a video shows: its poster while that is what the stage paints (falling back
 * to the current frame when the poster cannot be decoded), otherwise the current frame.
 */
export declare function videoPicture(doc: Document, video: HTMLVideoElement): Promise<PdfImageResource | undefined>;
export {};
//# sourceMappingURL=pdf-vector-media.d.ts.map