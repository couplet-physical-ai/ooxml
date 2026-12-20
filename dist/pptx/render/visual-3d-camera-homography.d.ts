/**
 * COM-measured camera homographies: the table lives in `ooxml-core/drawingml` (`camera-homography`)
 * so PDF export can use it too; this module re-exports it and turns one into a CSS `matrix3d`.
 *
 * @module render/visual-3d-camera-homography
 */
import type { Homography3 } from 'ooxml-core/drawingml';
export { CAMERA_HOMOGRAPHY_MAP, getCameraHomography, IDENTITY_HOMOGRAPHY_PRESETS, isIdentityHomography, type Homography3, } from 'ooxml-core/drawingml';
/**
 * Re-scale a unit-square homography to an element's actual on-screen
 * width/height and embed it as a CSS `matrix3d(...)` string.
 *
 * The homography is stored normalised to the unit square on BOTH the source
 * and destination sides (COM-verified size-invariant, see the module doc
 * comment); for an element of size (W, H) the general (possibly
 * non-square) rescale is `H' = diag(W,H,1) . H_unit . diag(1/W,1/H,1)`,
 * applied entry-wise below rather than via matrix multiplication.
 *
 * The 3x3 -> CSS 4x4 embedding (z-row/column identity, everything else zero)
 * reproduces the exact 2D projective divide on the element's z=0 plane:
 * `matrix3d(h11,h21,0,h31, h12,h22,0,h32, 0,0,1,0, h13,h23,0,h33)`. Must be
 * paired with `transform-origin: 0 0` (the homography already encodes
 * whatever translation the measured camera produces relative to the
 * element's own un-rotated top-left; a non-zero transform-origin would
 * double-apply it).
 */
export declare function homographyToMatrix3d(hUnit: Homography3, width: number, height: number): string;
