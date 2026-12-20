/**
 * Path and stop helpers of `morph-shape-carry`: an outline's commands, their
 * box-normalised interpolation, and the keyframe stops that bake it.
 *
 * @module render/morph-shape-carry-path
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { SvgPathCommand } from './morph-types.js';
/** Fewest stops baked into a per-stop track (clip or outline); never further apart than this. */
export declare const SHAPE_CARRY_STOPS = 12;
export declare function outlineCommands(element: PptxElement): SvgPathCommand[] | undefined;
/** Whether two outlines are the same commands with the same flags, so their vertices pair up. */
export declare function sameStructure(a: SvgPathCommand[], b: SvgPathCommand[]): boolean;
/**
 * The two outlines of a pair with one structure, so their vertices pair up:
 * as authored when they already share one, else blended (see
 * `morph-outline-blend`). `blended` says which.
 */
export declare function pairOutlines(from: PptxElement, to: PptxElement): {
    a: SvgPathCommand[];
    b: SvgPathCommand[];
    blended: boolean;
} | undefined;
/** Whether two same-structure outlines are the same shape relative to their boxes. */
export declare function sameRelativeGeometry(a: SvgPathCommand[], b: SvgPathCommand[], from: PptxElement, to: PptxElement): boolean;
export declare function lerp(a: number, b: number, p: number): number;
/** The pair's geometry at eased progress `p`, scaled from box-normalised units by `kx`, `ky`. */
export declare function geometryAt(a: SvgPathCommand[], b: SvgPathCommand[], from: PptxElement, to: PptxElement, p: number, kx: number, ky: number): string;
/** Scale every coordinate of a path by `kx`, `ky` (flags and rotations kept). */
export declare function scalePath(d: string, kx: number, ky: number): string;
export declare function round(value: number): number;
/**
 * The eased progress of each stop: evenly spaced, plus, where the outline's
 * share of the box changes by a large ratio `u0 -> u1`, spaced geometrically in
 * that share so no two neighbours differ by more than {@link MAX_STOP_RATIO}.
 */
export declare function stopProgress(u0: number, u1: number): number[];
/** One keyframe per stop, each carrying its slice of the morph curve to the next. */
export declare function bakeStops(progress: readonly number[], declarationsAt: (p: number) => string[]): string;
//# sourceMappingURL=morph-shape-carry-path.d.ts.map