/**
 * A straight line or connector carried the way PowerPoint's Morph carries it.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object, 2 s):
 * a 4 pt line (5.3 px) moving and growing 2.2x keeps its thickness for the whole
 * morph (5.00 to 5.08 px on every frame), where our journey scales the whole
 * wrapper and so the stroke with it (1.97 px growing to 5.33 px). The line's
 * ENDS travel from one slide's endpoints to the other's, and everything along
 * the line (dash lengths, arrowheads) scales with its length, never its width.
 *
 * The journey (`translate rotate scale`) is a property of the wrapper, so it is
 * undone per stop on the painted strand: the strand gets the similarity
 * transform that lands its own line on the interpolated endpoints, expressed
 * in the wrapper's frame (`M = W(p)^-1 * Sim(p)`), and a `stroke-width` that
 * the similarity's scale brings back to the line's width. Arrowhead markers
 * (sized in stroke widths) and dashes (user units) scale with the line.
 *
 * Both halves of a pair get the same line, so a ghost and its incoming half
 * stay on top of each other.
 *
 * @module render/morph-line-carry
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphAnimationStyle, MorphPair } from './morph-types.js';
/** Which half of a pair a carry is painted on: its box is the local frame. */
export type MorphLineHalf = 'from' | 'to';
/** The baked keyframes body for the painted strand of a line. */
export interface MorphLineCarry {
    readonly keyframes: string;
}
/** `[a, b, c, d, e, f]`: CSS `matrix()` order (`x' = a x + c y + e`, `y' = b x + d y + f`). */
export type Matrix = readonly [number, number, number, number, number, number];
export type Vec = readonly [number, number];
/** A matrix entry to five places: a rotation's sine is a long lever over a long line. */
export declare const precise: (value: number) => number;
export declare const IDENTITY: Matrix;
export declare const STOPS = 24;
export declare const EPSILON = 0.5;
export declare const DEG: number;
export declare function mul(m: Matrix, n: Matrix): Matrix;
export declare function invert(m: Matrix): Matrix | undefined;
export declare const translate: (x: number, y: number) => Matrix;
export declare const scale: (x: number, y: number) => Matrix;
export declare function rotate(deg: number): Matrix;
export declare function apply(m: Matrix, v: Vec): Vec;
/** The journey of one half's wrapper: its own box, and the keyframe values at each end. */
export interface Journey {
    readonly local: PptxElement;
    readonly shift: readonly [Vec, Vec];
    readonly turn: readonly [number, number];
    readonly stretch: readonly [Vec, Vec];
}
export declare function centre(el: PptxElement): Vec;
export declare function journeyOf(from: PptxElement, to: PptxElement, half: MorphLineHalf): Journey;
/** The wrapper's local-to-slide matrix at eased progress `p`. */
export declare function wrapperAt(journey: Journey, p: number): Matrix;
export declare function lineWidth(el: PptxElement): number;
/** Whether `element` is a straight, single-strand connector or line the carry can re-path. */
export declare function isCarriedLine(element: PptxElement): boolean;
/**
 * The carry for one half of a pair of straight lines whose box, rotation or
 * flips differ, or `undefined` when the pair is not one.
 */
export declare function buildMorphLineCarry(from: PptxElement, to: PptxElement, half: MorphLineHalf): MorphLineCarry | undefined;
/** The animation of one half's painted strand (`target: 'line'`), or none. */
export declare function buildMorphLineAnimations(pair: MorphPair, id: string, half: MorphLineHalf, durationMs: number, tag: string): MorphAnimationStyle[];
//# sourceMappingURL=morph-line-carry.d.ts.map