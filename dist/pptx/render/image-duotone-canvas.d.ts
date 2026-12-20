/**
 * Canvas-based duotone image effect.
 *
 * Implements the PowerPoint `<a:duotone>` element: converts each pixel to
 * grayscale luminance, then linearly maps luminance 0 -> color1 (shadows) and
 * luminance 255 -> color2 (highlights). Pure, framework-agnostic logic shared
 * by every binding (React / Vue / Angular).
 *
 * Note: this is the canvas/pixel duotone path; the SVG `<filter>` duotone
 * descriptor (`getDuotoneImageFilter`) lives in `image-effects.ts`.
 */
import type { RgbColor, ColorChangeResult } from './image-color-change.js';
/**
 * Map every pixel in `data` through a duotone gradient.
 *
 * Algorithm:
 * 1. Compute luminance using BT.601 weights: `L = 0.2126*R + 0.7152*G + 0.0722*B`
 * 2. Normalise L to 0-1 range (`t = L / 255`)
 * 3. Interpolate each channel: `out = shadow * (1 - t) + highlight * t`
 *
 * Mutates `data` in-place for performance. Alpha is preserved.
 */
export declare function mapDuotonePixels(data: Uint8ClampedArray, shadow: RgbColor, highlight: RgbColor): void;
/**
 * Load an image from a data-URL, apply a duotone colour mapping, and return
 * a new PNG data-URL.
 *
 * @param imageDataUrl   Source image (data-URL or blob URL).
 * @param shadowHex      Hex colour for shadows / dark tones (e.g. `#000080`).
 * @param highlightHex   Hex colour for highlights / light tones (e.g. `#FFD700`).
 * @returns Processed image as a PNG data-URL with dimensions.
 */
export declare function applyDuotone(imageDataUrl: string, shadowHex: string, highlightHex: string): Promise<ColorChangeResult>;
/** Build a deterministic cache key for duotone. */
export declare function buildDuotoneCacheKey(src: string, shadowHex: string, highlightHex: string): string;
/** Get cached duotone result or `undefined`. */
export declare function getDuotoneCachedResult(key: string): string | undefined;
/** Store a result in the cache, bounded by entry count and bytes. */
export declare function setDuotoneCachedResult(key: string, dataUrl: string): void;
/** Release transformed image data retained by the duotone cache. */
export declare function clearDuotoneCache(): void;
/** A named duotone colour preset (shadow + highlight). */
export interface DuotonePreset {
    /** i18n label key. */
    labelKey: string;
    /** Shadow (dark) colour hex. */
    shadow: string;
    /** Highlight (light) colour hex. */
    highlight: string;
}
/** Built-in duotone presets matching common PowerPoint options. */
export declare const DUOTONE_PRESETS: DuotonePreset[];
//# sourceMappingURL=image-duotone-canvas.d.ts.map