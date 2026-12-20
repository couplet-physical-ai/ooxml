/**
 * Trim-timeline geometry math for the trim-editing UI, shared by every
 * binding's trim scrubber (React `TrimTimeline`, Vue `MediaTrimTimeline.vue`,
 * Angular `media-trim-timeline.component.ts`, Svelte, vanilla).
 *
 * `trimEndMs` throughout this module is `p14:trim/@end`'s own on-the-wire
 * unit: the distance, in milliseconds, from the END of the clip, NOT an
 * absolute stop time. COM-verified ground truth (see
 * `PptxHandlerRuntimeMediaParsingUtils.ts`'s `MediaExtensionData` doc):
 * setting `Shape.MediaFormat.EndPoint = 29596` on a 30034ms clip round-trips
 * through real PowerPoint as `p14:trim end="438"` (30034 - 29596). Every
 * function here converts to/from an absolute position internally using the
 * caller-supplied `durationSeconds`, so a caller can keep storing and
 * round-tripping the raw distance-from-end value without doing that maths
 * itself.
 */
export type MediaTrimHandle = 'start' | 'end';
export interface MediaTimelineGeometry {
    startPercent: number;
    endPercent: number;
    playheadPercent: number;
}
export interface MediaTrimRange {
    trimStartMs: number;
    /** Distance, in ms, from the clip's END. See module doc. */
    trimEndMs: number;
}
export declare function formatMediaTime(seconds: number, fractionDigits?: 1 | 2): string;
export declare function formatMediaBookmarkTime(seconds: number): string;
/** Accept the displayed clock or seconds, keeping the stored precision for unchanged text. */
export declare function parseMediaBookmarkTime(value: string, previous?: number): number | undefined;
/**
 * Absolute trim-end position, in seconds, for a `trimEndMs` distance-from-tail
 * value. `0` (or a negative/unset value) means "play to the end of the clip".
 * The single place every binding's trim label and range validation should
 * derive the end position from, so none of them re-reads `trimEndMs` as if it
 * were an absolute stop time.
 */
export declare function mediaTrimEndSeconds(durationSeconds: number, trimEndMs: number): number;
/**
 * Inverse of {@link mediaTrimEndSeconds}: convert an absolute end position
 * (seconds) back to `p14:trim/@end`'s distance-from-tail milliseconds.
 */
export declare function mediaTrimEndMsFromSeconds(durationSeconds: number, endSeconds: number): number;
export declare function mediaTimeFromPointer(clientX: number, barLeft: number, barWidth: number, durationSeconds: number): number;
export declare function mediaTimelineGeometry(durationSeconds: number, trimStartMs: number, trimEndMs: number, currentTimeSeconds: number): MediaTimelineGeometry;
export declare function mediaTrimRangeForDrag(handle: MediaTrimHandle, pointerTimeSeconds: number, durationSeconds: number, trimStartMs: number, trimEndMs: number, minimumGapSeconds?: number): MediaTrimRange;
//# sourceMappingURL=media-trim-timeline.d.ts.map