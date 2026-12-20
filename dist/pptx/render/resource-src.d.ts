import type { MediaPptxElement, Model3DPptxElement } from 'ooxml-core/pptx';
/** Whether `src` may be the source of a picture (`<img>`, an SVG `<image>`, a poster). */
export declare function isSafeImageSrc(src: unknown): src is string;
/** Whether `src` may be the source of a clip (`<video>`, `<audio>`, `<source>`). */
export declare function isSafeMediaSrc(src: unknown): src is string;
/** A recovered OLE attachment is inline file data, not a link to another resource. */
export declare function embeddedOleDataUrl(src: unknown): string | undefined;
/** Whether `src` may be the source of a caption `<track>`. */
export declare function isSafeCaptionSrc(src: unknown): src is string;
/** `src` when {@link isSafeImageSrc} allows it, otherwise `undefined`. */
export declare function safeImageSrc(src: string | null | undefined): string | undefined;
/** `src` when {@link isSafeMediaSrc} allows it, otherwise `undefined`. */
export declare function safeMediaSrc(src: string | null | undefined): string | undefined;
/**
 * The source of a caption track: its `src` when {@link isSafeCaptionSrc} allows it, otherwise
 * its inline WebVTT `content` as a `data:` URL, otherwise `undefined`.
 */
export declare function captionTrackSrc(track: {
    readonly src?: string | undefined;
    readonly content?: string | undefined;
}): string | undefined;
/**
 * The playable source of a media element: its inline `mediaData`, otherwise its `mediaPath`
 * resolved through the viewer's media URLs, each only when {@link isSafeMediaSrc} allows it.
 */
export declare function mediaElementSrc(element: Pick<MediaPptxElement, 'mediaData' | 'mediaPath'>, mediaDataUrls: ReadonlyMap<string, string>): string | undefined;
/** The poster of a 3D model: its `posterImage` over its `imageData`, each only when safe. */
export declare function model3dPosterSrc(element: Pick<Model3DPptxElement, 'posterImage' | 'imageData'>): string | undefined;
//# sourceMappingURL=resource-src.d.ts.map