/**
 * Minimal GIF89a encoder (pure JS, no external dependency) plus pure
 * frame-planning helpers  -  shared by the React, Vue, and Angular bindings.
 *
 * The encoder uses median-cut colour quantisation (256 colours per frame) and
 * LZW compression. It carries no DOM/browser dependency  -  it operates on
 * pre-extracted `ImageData` objects  -  so each binding owns the rasterisation
 * (grabbing a canvas, calling `getImageData`) and the `Blob` wrapping, while
 * the byte encoding lives here once.
 *
 * No npm GIF library is depended on; this self-contained source replaces the
 * three previously-duplicated copies (React `export-gif-encoder.ts`, Vue
 * `gif-encoder.ts`, Angular `gif-export-helpers.ts`).
 */
/** A single GIF frame descriptor produced by the planning helpers. */
export interface GifFramePlan {
    /** 0-based slide index this frame corresponds to. */
    slideIndex: number;
    /** Frame delay in **centiseconds** (1 cs = 10 ms), as required by GIF89a. */
    delayCs: number;
}
/** Options controlling GIF frame planning. */
export interface GifPlanOptions {
    /** Total number of slides in the presentation. */
    totalSlides: number;
    /**
     * Duration each slide is shown, in **milliseconds** (default: 2000).
     * Per-slide overrides can be supplied via {@link slideTimingsMs}.
     */
    slideDurationMs?: number;
    /**
     * Per-slide duration overrides in milliseconds (index maps to slide index).
     * When a slide's index is present here its value takes precedence over
     * {@link slideDurationMs}.
     */
    slideTimingsMs?: number[];
}
/**
 * Compute the ordered list of {@link GifFramePlan} objects for a presentation.
 * All timing is derived here; nothing browser-specific is touched.
 */
export declare function planGifFrames(opts: GifPlanOptions): GifFramePlan[];
/**
 * Convert a slide duration in milliseconds to a GIF89a frame delay in
 * centiseconds (1 cs = 10 ms), clamped to a minimum of 1 cs.
 */
export declare function msToFrameDelayCs(ms: number): number;
/**
 * Longest allowed GIF frame side in pixels after capture (GIF encoding cost
 * grows with pixel count: every pixel is matched against a 256-colour
 * palette per frame). The default {@link clampGifDimensions} cap, and the
 * `maxSide` every binding's GIF export should use via
 * `resolveExportCaptureDecision` (`export-capture-decision.ts`) so the value
 * is fixed once instead of drifting per binding.
 */
export declare const GIF_POST_CAPTURE_MAX_SIDE = 1920;
/**
 * Clamp canvas/image dimensions so neither side exceeds `maxSide` pixels while
 * preserving the aspect ratio. When both dimensions are already within the
 * limit the original values are returned unchanged.
 */
export declare function clampGifDimensions(width: number, height: number, maxSide?: number): {
    width: number;
    height: number;
};
/** A single animated-GIF frame: raw RGBA pixels plus its dimensions. */
export interface GifFrame {
    imageData: ImageData;
    width: number;
    height: number;
    /**
     * Optional per-frame delay in **centiseconds** (1 cs = 10 ms). When set it
     * overrides the encoder-level delay for this frame only, which is how
     * per-slide durations from {@link planGifFrames} flow into the encoder.
     */
    delayCs?: number;
}
/** Options for {@link encodeGif}. */
export interface EncodeGifOptions {
    /**
     * Frame delay in **centiseconds** (1 cs = 10 ms). Applies to every frame
     * that does not carry its own {@link GifFrame.delayCs} override.
     * Default: 200 cs (2 s).
     */
    delayCs?: number;
    /** Number of times the animation loops (0 = loop forever, default). */
    loopCount?: number;
}
/**
 * Encode an ordered list of RGBA frames into an animated GIF89a byte sequence.
 *
 * Accepts either a bare `delayCs` number (React/Vue call style) or an
 * {@link EncodeGifOptions} object (Angular call style) as the second argument.
 *
 * @param frames Ordered frame descriptors (all must share identical dimensions).
 * @param delay  Per-frame delay in centiseconds, or an options object.
 * @returns Raw GIF89a bytes.
 */
export declare function encodeGif(frames: GifFrame[], delay?: number | EncodeGifOptions): Uint8Array;
//# sourceMappingURL=gif-encoder.d.ts.map