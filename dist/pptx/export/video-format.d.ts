/** Recording MIME types to try, most preferred first: WebM (VP9, VP8), then MP4 (H.264). */
export declare const VIDEO_MIME_CANDIDATES: readonly string[];
/** The container a recording is saved in. */
export type VideoContainer = 'webm' | 'mp4';
/** The recorder MIME type plus the blob type and file extension that go with it. */
export interface VideoRecordingFormat {
    /** Passed to `new MediaRecorder(stream, { mimeType })`. */
    mimeType: string;
    /** The container, which is also the download's file extension. */
    container: VideoContainer;
    /** The `Blob` type of the assembled recording (`video/webm` or `video/mp4`). */
    blobType: `video/${VideoContainer}`;
}
/** Thrown when the browser can record none of {@link VIDEO_MIME_CANDIDATES}. */
export declare class VideoExportUnsupportedError extends Error {
    constructor(message?: string);
}
/** The container a recorder MIME type (or blob type) records into. */
export declare function videoContainerOf(mimeType: string): VideoContainer;
/** The {@link VideoRecordingFormat} for one recorder MIME type. */
export declare function videoFormatOf(mimeType: string): VideoRecordingFormat;
type TypeSupport = (mimeType: string) => boolean;
/**
 * The first candidate the browser can record, or `null` when it can record none. Where
 * `MediaRecorder.isTypeSupported` is missing (no `MediaRecorder` global, as in a test that injects
 * its own recorder), support cannot be asked, so the first candidate is returned and the recorder
 * itself decides.
 */
export declare function pickVideoRecordingFormat(candidates?: readonly string[], isTypeSupported?: TypeSupport | undefined): VideoRecordingFormat | null;
/** {@link pickVideoRecordingFormat}, throwing {@link VideoExportUnsupportedError} when none is supported. */
export declare function requireVideoRecordingFormat(candidates?: readonly string[], isTypeSupported?: TypeSupport): VideoRecordingFormat;
/** The download name for a recorded video: `<baseName>.mp4` or `<baseName>.webm` from its type. */
export declare function videoFileName(baseName: string, video: Blob | VideoRecordingFormat | string): string;
export {};
//# sourceMappingURL=video-format.d.ts.map