/**
 * An elbow or curved connector carried the way PowerPoint's Morph carries it.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object, 2 s,
 * a 6 pt `bentConnector3` and `curvedConnector3`):
 *
 *  - the stroke keeps its width for the whole morph (8 px on every frame while
 *    the box grows 3x), where our journey scales the wrapper and the stroke with it;
 *  - the route is re-evaluated per frame from the interpolated box: the bend
 *    stays at its `adj` fraction of the box (0.50 on every frame), the
 *    segments grow with the box and the corners stay square;
 *  - a flip is a SIGNED extent that passes through zero: an elbow flipped
 *    horizontally narrows to a vertical bar and opens out mirrored, it does
 *    not swap sides or cross-fade;
 *  - an `adj` change moves the bend linearly from one fraction to the other.
 *
 * So each frame's path is the pair's unit-box route (evaluated unflipped, the
 * two ends' paths blended when their `adj` differ) mapped onto the interpolated
 * centre, SIGNED extent and rotation, drawn in slide coordinates. The strand
 * undoes the whole journey (`transform: W(p)^-1`), so the wrapper and the
 * inverse cancel and the stroke is drawn at its own width, uniformly, whatever
 * the anisotropic scale of the journey.
 *
 * Both halves of a pair get the same path, so a ghost and its incoming half
 * stay on top of each other. Arrowheads and dashes are not touched here.
 *
 * @module render/morph-connector-carry
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphAnimationStyle, MorphPair } from './morph-types.js';
/** Which half of a pair a carry is painted on: its box is the local frame. */
export type MorphConnectorHalf = 'from' | 'to';
/** Whether `element` is a single-strand elbow or curved connector the carry can re-path. */
export declare function isCarriedPathConnector(element: PptxElement): boolean;
/**
 * The baked keyframes body for the painted strand of one half of a pair of
 * elbow or curved connectors whose box, flips, rotation or `adj` differ, or
 * `undefined` when the pair is not one.
 */
export declare function buildMorphConnectorCarry(from: PptxElement, to: PptxElement, half: MorphConnectorHalf): string | undefined;
/** The animation of one half's painted strand (`target: 'line'`), or none. */
export declare function buildMorphConnectorAnimations(pair: MorphPair, id: string, half: MorphConnectorHalf, durationMs: number, tag: string): MorphAnimationStyle[];
//# sourceMappingURL=morph-connector-carry.d.ts.map