/**
 * SVG path parsing, serialization, equalization, and interpolation
 * for shape morphing during morph transitions.
 *
 * @module render/morph-svg-path
 */
import type { SvgPathCommand } from './morph-types.js';
/**
 * Parse an SVG path `d` attribute string into a sequence of commands.
 * Supports M, L, C, Q, Z, A, H, V, S and their lowercase variants.
 *
 * @param d - The SVG path `d` attribute string.
 * @returns An array of parsed SVG path commands.
 */
export declare function parseSvgPath(d: string): SvgPathCommand[];
/**
 * Serialize SVG path commands back to a `d` attribute string.
 *
 * @param commands - The SVG path commands to serialize.
 * @returns A string suitable for the `d` attribute of an SVG `<path>` element.
 */
export declare function serializeSvgPath(commands: SvgPathCommand[]): string;
/**
 * Equalise two SVG path command arrays so they have the same number of
 * commands and each corresponding pair has the same type and value count.
 *
 * Strategy:
 * - If one path is shorter, duplicate its last non-Z command to pad.
 * - If command types differ at a position, convert simpler commands
 *   (L -> C by creating a degenerate cubic) so both have the same type.
 * - Z commands are kept aligned.
 *
 * Returns null if the paths are too structurally different to interpolate.
 *
 * @param a - The first path command array.
 * @param b - The second path command array.
 * @returns A tuple of equalised path arrays, or null if incompatible.
 */
export declare function equalizePaths(a: SvgPathCommand[], b: SvgPathCommand[]): [SvgPathCommand[], SvgPathCommand[]] | null;
/**
 * Interpolate between two equalised SVG path command arrays at parameter t.
 * Both arrays must have the same length and matching command types.
 *
 * @param from - The starting path commands.
 * @param to - The ending path commands.
 * @param t - Interpolation parameter, clamped to [0, 1].
 * @returns Interpolated path commands.
 */
export declare function interpolatePaths(from: SvgPathCommand[], to: SvgPathCommand[], t: number): SvgPathCommand[];
//# sourceMappingURL=morph-svg-path.d.ts.map