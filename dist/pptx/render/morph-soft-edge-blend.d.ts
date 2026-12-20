/**
 * A soft edge (`a:softEdge`) dissolved the way PowerPoint dissolves it.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object) on a
 * rectangle with a 20 pt soft edge growing from 200 x 120 pt to 440 x 240 pt:
 * mid-morph there are TWO renders of the shape, each with its own feather
 * scaled with the box (`W(p) / W0` and `W(p) / W1` times the authored radius),
 * and they are cross-dissolved per pixel as `(1 - p) A + p B`. That blend
 * reproduces the feather profile across the edge within 0.002-0.005 coverage at
 * every frame; one feather riding the box is 0.01-0.07 off.
 *
 * The soft edge is an SVG filter fixed in the element's own frame, which no
 * keyframe can reach, so the feather cannot be tweened on one element. But a
 * ghost (the outgoing half, scaled up from its own size) and the incoming half
 * (scaled down from its final size) each carry their own feather in exactly the
 * frame PowerPoint scales it in. Dissolving the two additively is the measured
 * blend, so a soft-edged pair is handed to the crossfade group like restyled
 * text is (see `morph-text-blend` and `morph-crossfade-group`).
 *
 * @module render/morph-soft-edge-blend
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphLiftContext } from './morph-text-blend.js';
/**
 * Whether a matched pair's soft edge looks different at its two ends: the
 * radius differs, or it is the same radius on a box of another size (the
 * feather scales with the box, so each end is a different render).
 */
export declare function morphSoftEdgeBlends(from: PptxElement, to: PptxElement): boolean;
/**
 * Incoming ids of the soft-edged pairs to lift into a crossfade group, plus the
 * shapes that rise into the overlay with them (the same rule as restyled text).
 *
 * @param context - The slides, pairs and what the overlay already paints.
 * @param dissolvingInIds - Incoming ids whose half fades in over its ghost.
 */
export declare function resolveMorphSoftEdgeLifts(context: MorphLiftContext, dissolvingInIds: ReadonlySet<string>): Set<string>;
//# sourceMappingURL=morph-soft-edge-blend.d.ts.map