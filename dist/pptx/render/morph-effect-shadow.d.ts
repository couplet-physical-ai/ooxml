/**
 * The `box-shadow` list that cross-dissolves a morphing shape's two outer
 * shadows the way PowerPoint does: per pixel `(1 - p) A + p B`.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object,
 * 2 s) on a rectangle growing from 200 x 120 pt to 440 x 240 pt with a hard
 * black shadow 20 pt at 45 degrees: where the outgoing and the incoming shadow
 * overlap, the shadow reads alpha 1.00 at EVERY frame (0.99-1.00 with a fill
 * change as well), while each one alone reads `1 - p` and `p`. With the
 * shadow at 50 % transparency the overlap holds 0.52 throughout and each alone
 * fades from 0.52. That is a true cross-dissolve of two renders, not two fades
 * stacked: two layers of one `box-shadow` composite source-over, so the
 * overlap dipped to 0.75 at the midpoint.
 *
 * The overlap of two hard shadows of the same box is itself a rectangle, so an
 * extra layer on top of the two fades can paint exactly the missing alpha
 * there: `box-shadow` draws a box-shaped rectangle, a negative spread shrinks
 * it evenly, and a few of them side by side tile any narrower rectangle (tiles
 * that cross each other only composite right at alpha 1, so a translucent
 * overlap gets one centred tile and leaves two end strips to the plain fades).
 * Its alpha and colour are solved per keyframe so the stack composites to the
 * dissolve (`overlapColor`). Blurred shadows get the same layer with the
 * smaller blur: exact where both are solid, an approximation in their fringes
 * (in a 1-D model of a 300 px shadow, mean error 0.003-0.028 against 0.11-0.135
 * without it, for blur deviations of 5-26 px).
 *
 * Measured after (same deck, ours vs PowerPoint): the hard shadow's overlap
 * reads 1.00 at 10-90 % where it read 0.93, 0.83, 0.77, 0.77, 0.81, 0.86, and
 * the translucent one holds 0.50, its own still alpha (PowerPoint's is 0.52),
 * where it dipped to 0.45.
 *
 * @module render/morph-effect-shadow
 */
/** One parsed `box-shadow` layer, lengths in the half's local px. */
export interface ShadowLayer {
    inset: boolean;
    /** Offset x, offset y, then optional blur and spread. */
    lengths: number[];
    /** RGB 0-255 and alpha 0-1. */
    color: [number, number, number, number];
}
/** Where two outer layers overlap, as layers to paint there, or `undefined` when none can. */
export interface ShadowOverlap {
    readonly tiles: ReadonlyArray<{
        dx: number;
        dy: number;
        spread: number;
    }>;
    readonly blur: number;
}
/**
 * The overlap of outgoing layer `a` and incoming layer `b`, both already in
 * the half's local frame of `width` x `height`.
 */
export declare function shadowOverlap(a: ShadowLayer, b: ShadowLayer, width: number, height: number): ShadowOverlap | undefined;
type Rgba = [number, number, number, number];
/**
 * The overlap layer's colour at progress `p`, painted over the fades below it.
 *
 * `alone`: this half paints both fades itself, `b` at `p` over `a` at `1 - p`,
 * and the stack has to composite to `(1 - p) A + p B`. `underGhost`: the
 * outgoing ghost paints `A` at `1 - p` OVER this half (`b` at `p` only), so
 * this half's own stack has to be whatever that composites to the dissolve.
 */
export declare function overlapColor(a: Rgba, b: Rgba, p: number, mode: 'alone' | 'underGhost'): Rgba | undefined;
/** One layer as `box-shadow` text, with its colour's alpha multiplied by `alpha`. */
export declare function serializeShadow(layer: ShadowLayer, alpha: number): string;
/** The overlap's tiles painted in `color`. */
export declare function serializeOverlap(overlap: ShadowOverlap, color: Rgba): string[];
export {};
//# sourceMappingURL=morph-effect-shadow.d.ts.map