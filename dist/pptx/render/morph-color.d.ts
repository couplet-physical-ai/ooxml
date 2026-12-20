/**
 * Colour parsing and interpolation utilities for morph transitions.
 *
 * Provides functions to parse hex colour strings into RGBA components,
 * linearly interpolate between two colours, and convert RGBA back to hex.
 *
 * @module render/morph-color
 */
import type { RgbaColor } from './morph-types.js';
/**
 * Parse a hex colour string (3, 4, 6, or 8 digits) into RGBA components.
 * Returns null for invalid or missing inputs.
 *
 * @param hex - A CSS hex colour string, optionally prefixed with `#`.
 * @returns Parsed RGBA components or null if the input is invalid.
 */
export declare function parseHexColor(hex: string | undefined): RgbaColor | null;
/**
 * Linearly interpolate between two RGBA colours at parameter t (0-1).
 * Returns a CSS rgba() string.
 *
 * @param from - The starting colour.
 * @param to - The ending colour.
 * @param t - Interpolation parameter, clamped to [0, 1].
 * @returns A CSS `rgba(r, g, b, a)` string.
 */
export declare function lerpColor(from: RgbaColor, to: RgbaColor, t: number): string;
/**
 * Convert an RgbaColor back to a hex string (6-digit or 8-digit if alpha < 1).
 *
 * @param c - The RGBA colour to convert.
 * @returns A hex colour string prefixed with `#`.
 */
export declare function rgbaToHex(c: RgbaColor): string;
//# sourceMappingURL=morph-color.d.ts.map