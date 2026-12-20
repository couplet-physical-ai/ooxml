/**
 * A picture's native (unscaled) pixel dimensions, probed once per source and
 * cached, for CSS math that must be relative to the image's OWN size rather
 * than the box that paints it.
 *
 * `a:tile/@sx`/`@sy` (ECMA-376 §20.1.8.58) is one such consumer: it is a
 * percentage of the picture's native pixel size, not of the container CSS
 * `background-size: <percent>` resolves against (see `image-tiling.ts`).
 * There is no CSS-only way to express "N% of this image's own intrinsic
 * size" for a `background-image` layer (an `<img>` gets free intrinsic
 * sizing via `width/height: auto`, but a repeating background layer does
 * not), so the number has to come from a real decode.
 *
 * Framework-agnostic (`Image`/browser-only): each binding wraps
 * {@link probeNativeImageSize} in its own reactive primitive (a hook, a
 * `ref` + effect, a signal) to re-render once the async probe resolves,
 * using {@link getCachedNativeImageSize} for the synchronous fast path on
 * every render after the first.
 *
 * @module render/image-native-size
 */
/** A picture's native, unscaled pixel dimensions. */
export interface NativeImageSize {
    width: number;
    height: number;
}
/**
 * The cached native size for `src`, if it has already been probed. Always
 * safe to call during render: it never triggers a decode.
 */
export declare function getCachedNativeImageSize(src: string | undefined): NativeImageSize | undefined;
/**
 * Decode `src` far enough to read its intrinsic pixel size, caching the
 * result (and de-duping concurrent callers for the same `src`). Resolves to
 * `undefined` when running outside a browser (`Image` unavailable), the
 * source fails to load, or reports a zero size.
 */
export declare function probeNativeImageSize(src: string): Promise<NativeImageSize | undefined>;
/** Release retained source URLs and ignore results from probes already in flight. */
export declare function clearNativeImageSizeCache(): void;
/** Test-only compatibility alias. */
export declare function _resetNativeImageSizeCacheForTests(): void;
