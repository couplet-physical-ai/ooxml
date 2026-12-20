import type { PptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../../types.js';
/** Fixed size (px) of an inserted audio player strip. */
export declare const MEDIA_AUDIO_SIZE: {
    readonly width: 420;
    readonly height: 64;
};
/** Default and cap (px) of an inserted video; the aspect is kept when it can be probed. */
export declare const MEDIA_VIDEO_MAX_SIZE: {
    readonly width: 640;
    readonly height: 360;
};
/** A video data URL's natural size, capped to {@link MEDIA_VIDEO_MAX_SIZE}. */
export declare function probeVideoSize(doc: Document, dataUrl: string): Promise<{
    width: number;
    height: number;
}>;
/**
 * A centred media element for `file`, read as a data URL. Resolves null for a file that is not
 * audio or video, or that cannot be read.
 */
export declare function mediaElementFromFile(file: File, canvasSize: CanvasSize, doc?: Document): Promise<PptxElement | null>;
//# sourceMappingURL=media-element-from-file.d.ts.map