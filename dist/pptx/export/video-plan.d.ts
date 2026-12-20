/**
 * Pure video (WebM) export planning helpers shared by every binding's video
 * export. Frame-segment timing, fps -> frame-interval maths, and MediaRecorder
 * MIME-type selection. No DOM, no canvas, no MediaRecorder instance: the binding
 * owns the actual `recordWebm` driver that consumes these plans.
 *
 * `pickSupportedMimeType` wraps `MediaRecorder.isTypeSupported` (a static
 * browser API, not a DOM node) and degrades gracefully in SSR / non-browser
 * environments.
 */
/** Timing plan for one slide's contribution to the video. */
export interface VideoSegmentPlan {
    /** 0-based slide index. */
    slideIndex: number;
    /** Duration this segment should be held, in milliseconds. */
    durationMs: number;
    /** Target frame rate used to compute the segment frame count. */
    fps: number;
    /** Total number of draw-loop iterations for this segment at `fps`. */
    frameCount: number;
}
/** Options for {@link planVideoSegments}. */
export interface VideoPlanOptions {
    /** Total number of slides. */
    totalSlides: number;
    /**
     * Default slide display duration in milliseconds (default: 3000).
     * Overridden per-slide by {@link VideoPlanOptions.slideTimingsMs}.
     */
    slideDurationMs?: number;
    /**
     * Per-slide duration overrides in milliseconds (index maps to slide index).
     * `undefined` entries fall back to `slideDurationMs`.
     */
    slideTimingsMs?: number[];
    /**
     * Desired recording frame rate in frames-per-second (default: 30).
     * Used to compute the number of draw iterations per segment.
     */
    fps?: number;
}
/**
 * Compute an ordered list of {@link VideoSegmentPlan} objects for a
 * presentation video. Nothing browser-specific is touched.
 *
 * @param opts - Planning options.
 * @returns One {@link VideoSegmentPlan} per slide, in slide order (0-based).
 */
export declare function planVideoSegments(opts: VideoPlanOptions): VideoSegmentPlan[];
/**
 * Default ordered MIME-type candidates for WebM recording, most preferred first.
 * Pass to {@link pickSupportedMimeType} or directly to a `recordWebm` driver.
 */
export declare const WEBM_MIME_CANDIDATES: readonly string[];
/**
 * Select the first MIME type from `candidates` that `MediaRecorder.isTypeSupported`
 * accepts, falling back to the last candidate when none is supported.
 *
 * @param candidates - Ordered MIME type strings to test (most preferred first).
 * @returns The first supported MIME type, or the last candidate as the fallback.
 * @throws When `candidates` is empty.
 */
export declare function pickSupportedMimeType(candidates: string[]): string;
/**
 * Compute the frame interval in milliseconds for a target frame rate.
 *
 * @param fps - Desired frames per second (must be > 0).
 */
export declare function fpsToFrameIntervalMs(fps: number): number;
/**
 * Compute the number of draw-loop frames needed to fill a segment of `durationMs`
 * at `fps`. Always at least 1.
 *
 * @param durationMs - Segment duration in milliseconds.
 * @param fps        - Frame rate in frames per second.
 */
export declare function segmentFrameCount(durationMs: number, fps: number): number;
/**
 * Stop every track on a `canvas.captureStream()` `MediaStream`.
 *
 * `MediaRecorder.stop()` only stops the recorder; the underlying capture
 * stream it was constructed from keeps its track live and compositing frames
 * from the source canvas indefinitely otherwise. Every binding's `recordWebm`
 * driver must call this once recording is done - on success, on a
 * `MediaRecorder` error, and on `AbortSignal` cancellation alike - or each
 * video export leaks one live capture track for the rest of the page's
 * lifetime, degrading a session that exports more than once. Pass
 * `recorder.stream` (every `MediaRecorder` exposes the stream it was built
 * from) so callers need not keep a separate reference to the stream.
 *
 * @param stream - The `MediaStream` to stop, typically `recorder.stream`.
 */
export declare function stopCaptureStream(stream: MediaStream): void;
//# sourceMappingURL=video-plan.d.ts.map