/** Decodes an image URL (typically a `data:` URL) and resolves its sampled colour, or `undefined` when it cannot be decoded. */
export type BarFacePictureSampler = (imageUrl: string) => Promise<string | undefined>;
/**
 * Synchronously read a previously-resolved sample. `undefined` means either
 * "not sampled yet" (call {@link ensureBarFacePicturePixelSampled} to start)
 * or "sampled, but no colour could be decoded" (e.g. no DOM); the caller
 * cannot tell these apart and does not need to, since both keep using the
 * pre-existing resolved point/series colour fallback.
 */
export declare function getCachedBarFacePicturePixelColor(imageUrl: string): string | undefined;
/**
 * Subscribe to every sample that resolves (successfully or not). Fires once
 * per {@link ensureBarFacePicturePixelSampled} call that was not already
 * cached/in-flight. A binding calls this once per mounted chart and forces a
 * view-model rebuild in the listener; it does not need to filter by image
 * URL, since a rebuild the sample did not affect is a cheap no-op diff.
 */
export declare function subscribeBarFacePicturePixelSamples(listener: () => void): () => void;
/**
 * A monotonically increasing counter, bumped once per resolved sample.
 * Framework `useSyncExternalStore`-style hooks (React) use this as the
 * snapshot value paired with {@link subscribeBarFacePicturePixelSamples}: a
 * plain number compares cheaply with `Object.is`, unlike re-deriving a
 * snapshot object on every call.
 */
export declare function getBarFacePicturePixelSampleVersion(): number;
/**
 * Decode `imageUrl` via the browser's `Image` + `<canvas>` pipeline and read
 * the pixel at (0,0) - PowerPoint's own sample point (see this module's doc
 * comment). Resolves to `undefined` outside a DOM (SSR, headless vitest) or
 * on any decode failure; the caller's fallback (the resolved point/series
 * colour) is never worse than what shipped before this module existed.
 *
 * Drawing with an explicit 1x1 SOURCE rect (not a full-image draw scaled down
 * to a 1x1 canvas) is load-bearing: scaling the whole image down would let
 * the browser box-filter/average pixels, which is exactly the "solid
 * majority colour" reading COM ground truth already ruled out (a 16x16
 * mostly-red image with one green corner pixel painted the untargeted face
 * solid GREEN, not red).
 *
 * Resolves to a `#rrggbb` HEX string, matching every other colour this
 * renderer passes through `tint`/`shade` (`chart-palette.ts`'s `hexToRgb`
 * only parses hex, not `rgb(...)`).
 */
export declare function decodeFirstPixelColor(imageUrl: string): Promise<string | undefined>;
/**
 * Kick off sampling `imageUrl` if it is not already cached or in flight.
 * Fire-and-forget: never throws, never returns the sample itself (read it
 * back via {@link getCachedBarFacePicturePixelColor} once
 * {@link subscribeBarFacePicturePixelSamples} fires). Safe to call on every
 * view-model build; a cached/in-flight URL is a single `Map` lookup.
 * Completed samples and pending requests share a 128-entry/8 MiB admission
 * budget. Full or oversized sources keep the caller's existing colour fallback
 * until the cache is released; admitted samples are not evicted by broadcasts.
 */
export declare function ensureBarFacePicturePixelSampled(imageUrl: string, sampler?: BarFacePictureSampler): void;
/**
 * Resolve `imageUrl`'s sampled first-pixel colour for use THIS render: an
 * already-cached/synchronously-decoded result is returned immediately (no
 * flash); otherwise this tries the synchronous decoder once, caching and
 * returning its result if it succeeds, and only falls back to kicking off
 * the async `Image`/`<canvas>` decode (returning `undefined` for this
 * render, resolved later via {@link subscribeBarFacePicturePixelSamples})
 * when the sync decoder cannot handle the format.
 */
export declare function resolveBarFacePicturePixelColor(imageUrl: string): string | undefined;
/** Release sampled source URLs without removing subscriptions owned by other live stages. */
export declare function clearBarFacePicturePixelCache(): void;
/** Test-only: reset every module-level cache/subscription between specs. */
export declare function resetBarFacePicturePixelCacheForTests(): void;
//# sourceMappingURL=chart-bar3d-face-picture-sample.d.ts.map