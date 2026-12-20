/**
 * `a:bevelT/@prst` cross-sections for the lit SmartArt 3D solids
 * (framework-agnostic, pure).
 *
 * A profile is a polyline from the shape's outline (`s = 0`, `t = 0`) to the
 * inner edge of the bevel (`s = 1`, `t = 1`): `s` is the inset as a fraction
 * of the bevel width, `t` the height as a fraction of the bevel height. The
 * shapes follow the ECMA-376 20.1.10.9 preset silhouettes, tuned against the
 * PowerPoint exports of the SmartArt bevel quick styles
 * (`e2e/fixtures/three-d-parity/gt`): `circle` (Polished) is a quarter round,
 * `relaxedInset` (Inset) dips into a groove before rising to the face, which
 * is what paints its dark outer line and bright inner ridge.
 *
 * @module render/smartart-3d-bevel-profile
 */
/** One sample of a bevel cross-section. */
export interface BevelProfilePoint {
    /** Inset from the outline, as a fraction of the bevel width (0..1). */
    s: number;
    /** Height above the bevel's base, as a fraction of the bevel height. */
    t: number;
}
/**
 * The cross-section for a bevel preset token; unknown tokens fall back to
 * `circle` (the ECMA-376 default for an `a:bevelT` without `@prst`).
 */
export declare function getSmartArtBevelProfile(profile: string | undefined): BevelProfilePoint[];
//# sourceMappingURL=smartart-3d-bevel-profile.d.ts.map