/**
 * Generic "unit square -> quadrilateral" projective homography solver
 * (framework-agnostic, no OOXML-specific knowledge).
 *
 * Split out of `visual-3d-camera-parametric.ts` so that module's own math
 * (the actual camera model) is not tangled with this general-purpose closed
 * form, and so it can be unit-tested in isolation against hand-computed
 * cases. This is the standard "map a square to an arbitrary convex
 * quadrilateral" projective transform (P. Heckbert, "Fundamentals of Texture
 * Mapping and Image Warping", UC Berkeley MS thesis, 1989, §3): given the
 * four destination points the unit square's corners `(0,0) (1,0) (0,1)
 * (1,1)` map to, it returns the unique 3x3 homography (`h33` normalised to
 * 1) reproducing exactly those four correspondences - the same
 * {@link Homography3} shape `visual-3d-camera-homography`'s COM-measured
 * preset table already uses, so its `homographyToMatrix3d` embedding is
 * reused unchanged for a homography built by this module too.
 *
 * @module render/visual-3d-camera-homography-math
 */
import type { Homography3 } from './visual-3d-camera-homography.js';
/** A 2D point. */
export interface Point2 {
    x: number;
    y: number;
}
/**
 * Solve the projective homography mapping the unit square's corners
 * `(0,0)->d00`, `(1,0)->d10`, `(0,1)->d01`, `(1,1)->d11`. Degenerates
 * gracefully to the identity when all four destinations equal their source
 * (avoids a division by zero the affine special case would otherwise need to
 * guard separately).
 */
export declare function unitSquareToQuadHomography(d00: Point2, d10: Point2, d01: Point2, d11: Point2): Homography3;
/** Apply a {@link Homography3} to a single point (for tests / sanity checks). */
export declare function applyHomography(h: Homography3, p: Point2): Point2;
