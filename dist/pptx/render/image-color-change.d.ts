/**
 * Canvas-based image colour change (chroma keying).
 *
 * Implements the PowerPoint `<a:clrChange>` element which replaces one colour
 * range in an image with another (like green-screen removal). Pure,
 * framework-agnostic logic shared by every binding (React / Vue / Angular).
 *
 * The pixel helpers operate on a raw `Uint8ClampedArray`; the high-level
 * `applyColorChange` touches `Image`/`document`/`canvas` but only inside the
 * browser code path, so the pure helpers stay testable without a DOM.
 *
 * Note: this is distinct from `image-effects.ts` in this folder, which builds
 * SVG `<filter>` descriptors from `PptxImageEffects`. This module is the
 * canvas/pixel chroma-key path.
 */
/** RGB triplet (0-255 per channel). */
export interface RgbColor {
    r: number;
    g: number;
    b: number;
}
/** Result of `applyColorChange`: the processed data-URL plus dimensions. */
export interface ColorChangeResult {
    dataUrl: string;
    width: number;
    height: number;
}
/**
 * Parse a hex colour string (`#RRGGBB` or `RRGGBB`) into an {@link RgbColor}.
 * Returns `null` if the string is not a valid 6-digit hex colour.
 */
export declare function parseHexToRgb(hex: string): RgbColor | null;
/**
 * Euclidean distance between two RGB colours.
 * Range: 0 (identical) to ~441.67 (black to white).
 */
export declare function colorDistance(a: RgbColor, b: RgbColor): number;
/**
 * Maximum possible Euclidean distance in RGB space (sqrt(255^2 + 255^2 + 255^2)).
 */
export declare const MAX_COLOR_DISTANCE: number;
/**
 * Convert a tolerance percentage (0-100) to an absolute RGB-space distance
 * threshold suitable for {@link replacePixels}.
 *
 * 0 -> exact match only; 100 -> match everything.
 */
export declare function toleranceToThreshold(tolerancePct: number): number;
/**
 * Replace pixels in `data` that are within `threshold` distance of `fromColor`.
 *
 * If `toTransparent` is true the target pixels become fully transparent
 * (alpha = 0) regardless of `toColor`.
 *
 * Mutates `data` in-place for performance.
 */
export declare function replacePixels(data: Uint8ClampedArray, fromColor: RgbColor, toColor: RgbColor, threshold: number, toTransparent: boolean): void;
/** Default tolerance percentage for colour change matching. */
export declare const DEFAULT_COLOR_CHANGE_TOLERANCE = 12;
/**
 * Load an image from a data-URL (or any URL), process its pixels to replace
 * `fromColor` with `toColor`, and return a new PNG data-URL.
 *
 * @param imageDataUrl  Source image (data-URL or blob URL).
 * @param fromHex       Hex colour to match (e.g. `#00FF00`).
 * @param toHex         Hex colour to replace with (e.g. `#FF0000`).
 * @param tolerancePct  Match tolerance 0-100 (default {@link DEFAULT_COLOR_CHANGE_TOLERANCE}).
 * @param toTransparent If true, matched pixels become fully transparent.
 * @returns Processed image as a PNG data-URL with dimensions.
 */
export declare function applyColorChange(imageDataUrl: string, fromHex: string, toHex: string, tolerancePct?: number, toTransparent?: boolean): Promise<ColorChangeResult>;
/** Build a deterministic cache key. */
export declare function buildCacheKey(src: string, fromHex: string, toHex: string, tolerancePct: number, toTransparent: boolean): string;
/** Get cached result or `undefined`. */
export declare function getCachedResult(key: string): string | undefined;
/** Store a result in the cache, bounded by entry count and bytes. */
export declare function setCachedResult(key: string, dataUrl: string): void;
/** Release transformed image data retained by the colour-change cache. */
export declare function clearColorChangeCache(): void;
//# sourceMappingURL=image-color-change.d.ts.map