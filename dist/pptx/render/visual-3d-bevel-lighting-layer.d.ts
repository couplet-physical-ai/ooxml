/**
 * Per-side filter-parameter resolution for the bevel lighting filter.
 *
 * Split out of `visual-3d-bevel-lighting.ts` to keep that module under the
 * repo's ~300 LOC guideline: this file resolves ONE bevel side's numeric
 * filter-primitive parameters (azimuth/elevation/blur/material response),
 * `visual-3d-bevel-lighting.ts` turns a resolved layer into `<fe*>` markup.
 *
 * @module render/visual-3d-bevel-lighting-layer
 */
import type { BevelLightingSceneParams } from './visual-3d-bevel-lighting.js';
/**
 * Resolve the SVG `feDistantLight` azimuth (degrees) for one bevel side.
 * `rigInverted` is `LIGHT_RIG_LIGHTING`'s COM-measured `invertedDirection`
 * flag (see that table's doc comment): 10 of the 27 `a:lightRig/@rig` tokens
 * measure their highlight on the edge OPPOSITE `dir`, the same kind of 180deg
 * flip `isBevelProfileInverted` already applies for `softRound`, so it
 * combines with (multiplies) the existing profile/bottom-bevel inversions
 * rather than replacing them.
 */
export declare function resolveAzimuthDeg(bevelType: string, lightRigDirection: string | undefined, isBottom: boolean, rigInverted: boolean): number;
/** One bevel side's resolved filter-primitive parameters. */
export interface BevelFilterLayer {
    index: number;
    blurStdDev: number;
    morphologyRadius?: number | undefined;
    /**
     * `feFuncA type="table"` stops reshaping the blur(+erode) height ramp into
     * a non-monotonic (two-lobe) profile before it is lit, for the 3 profiles
     * whose COM cross-section needs one (see `BevelProfileHeightMap
     * .heightTransferTable`'s doc comment). `undefined` for every other
     * profile, which lights the blur(+erode) ramp directly, unchanged.
     */
    heightTransferTable?: readonly number[] | undefined;
    surfaceScale: number;
    azimuthDeg: number;
    elevationDeg: number;
    /**
     * The specular light's OWN elevation, decoupled from `elevationDeg`
     * (diffuse) when the material carries a `specularElevationCapDeg` (see
     * `MaterialLighting`'s doc comment). Equal to `elevationDeg` for every
     * material without a cap, so this is a no-op for all of them.
     */
    specularElevationDeg: number;
    diffuseConstant: number;
    specularConstant: number;
    specularExponent: number;
    lightingColor: string;
}
export declare function resolveLayer(index: number, bevelType: string, widthEmu: number | undefined, heightEmu: number | undefined, isBottom: boolean, scene: BevelLightingSceneParams | undefined, material: string | undefined): BevelFilterLayer;
