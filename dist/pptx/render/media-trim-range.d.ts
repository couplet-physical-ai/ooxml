/**
 * Trim-range validation and labelling for the media inspector, shared by every
 * binding's trim editor.
 *
 * `trimEndMs` is `p14:trim/@end`'s on-the-wire unit: the distance in
 * milliseconds from the END of the clip (COM-verified, see
 * `media-trim-timeline.ts`), not an absolute stop time. The inspector shows the
 * user an absolute "End (mm:ss)" position, so this module owns both directions
 * of that conversion in ms; `media-trim-timeline.ts` has the seconds variants
 * the scrubber geometry uses.
 *
 * @module media-trim-range
 */
/** Why a trim range is rejected; bindings map these onto their i18n keys. */
export type MediaTrimRangeError = 'negative' | 'startAfterEnd' | 'beyondDuration';
/**
 * Absolute trim-end position in ms for a distance-from-tail `trimEndMs`.
 * `0` (or an unset/negative value) means "play to the end". When the clip
 * duration is unknown (`durationMs <= 0`) the raw value is returned unchanged
 * because there is nothing to measure the tail from.
 */
export declare function mediaTrimEndAbsoluteMs(durationMs: number, trimEndMs: number): number;
/**
 * Inverse of {@link mediaTrimEndAbsoluteMs}: convert the absolute end position
 * a user typed back into `p14:trim/@end`'s distance-from-tail ms. An end at or
 * past the clip's tail (or an unknown duration) stores `0`, "no end trim".
 */
export declare function mediaTrimEndMsFromAbsoluteMs(durationMs: number, absoluteEndMs: number): number;
/**
 * Validate a trim range. `durationMs` of 0 means "unknown" and skips the bound
 * checks (and, because the end position is only known relative to the tail,
 * the start-before-end check too).
 */
export declare function validateMediaTrimRange(trimStartMs: number, trimEndMs: number, durationMs: number): MediaTrimRangeError | null;
/**
 * Effective trimmed playback length in ms. Falls back to the full duration
 * when the range is empty, inverted, or the duration is unknown.
 */
export declare function trimmedMediaDurationMs(trimStartMs: number, trimEndMs: number, durationMs: number): number;
//# sourceMappingURL=media-trim-range.d.ts.map