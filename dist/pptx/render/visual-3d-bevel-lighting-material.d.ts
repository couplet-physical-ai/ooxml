/**
 * Material -> `feDiffuseLighting`/`feSpecularLighting` response table.
 *
 * Split out of `visual-3d-bevel-lighting-tables.ts` to keep both files under
 * the repo's ~300 LOC guideline; see that module's doc comment for the other
 * two axes (bevel profile height-map shape, light rig elevation).
 *
 * @module render/visual-3d-bevel-lighting-material
 */
/** feDiffuseLighting/feSpecularLighting constants for a material preset. */
export interface MaterialLighting {
    diffuseConstant: number;
    specularConstant: number;
    specularExponent: number;
    /** `lighting-color` for both primitives; a hex string. */
    lightingColor: string;
    /**
     * Multiplies the profile-derived `surfaceScale` (default 1 = unchanged).
     * Calibrated per material against the COM highlight/shadow table (see
     * this module's doc comment): a material whose true shadow-side
     * reflectance sits far above a fully-shadowed (`N.L <= 0`, clamped to
     * black) diffuse response needs a SHALLOWER effective height map (a
     * smaller multiplier) so fewer height-map texels clamp to zero at the
     * measurement offset, not a differently-shaped one.
     */
    surfaceScaleMultiplier: number;
    /**
     * Caps the `feSpecularLighting` light's OWN elevation at this value
     * (degrees), independent of the diffuse `a:lightRig` elevation table.
     * `undefined` (every material except `metal`) means the specular light
     * reuses the diffuse elevation unchanged, today's behaviour. See
     * `visual-3d-bevel-lighting.ts`'s module doc for why this exists: at a
     * flat (unbevelled) normal, `feSpecularLighting`'s closed-form hot-spot
     * brightness is `specularConstant * max(0, N.H)^specularExponent`, and
     * `N.H` -> 1 as the light elevation -> 90deg, so a high-elevation rig
     * (`flat`, `contrasting`, `threePt`, ...) saturates the ENTIRE shape, not
     * just its bevel band, for any material with a non-negligible
     * `specularConstant`. Capping only the SPECULAR light's elevation (never
     * the diffuse one, so diffuse shading is untouched) bounds `N.H` below 1
     * for those rigs while leaving already-low-elevation rigs (`morning`,
     * `sunrise`, ...) unchanged, since `Math.min(rigElevationDeg, cap)` is a
     * no-op below the cap.
     */
    specularElevationCapDeg?: number;
}
/**
 * `a:sp3d/@prstMaterial` -> lighting response. COM-measured (2026-09, real
 * PowerPoint, `Slide.Export`, 0.15in-from-edge sample) comparing `matte`
 * against `metal` at `dir="t"`/`"r"`/`"b"`/`"l"` for `circle`/`angle`/
 * `hardEdge`/`softRound` (32 samples; mean highlight/shadow brightness,
 * 0-255, averaged over direction): `metal` measured UNIFORMLY BRIGHTER than
 * `matte` at BOTH the highlight and shadow sample points in every profile
 * (circle 221/178 vs 137/90, angle 141/86 vs 139/64, hardEdge 137/137 vs
 * 133/133, softRound 85/141 vs 63/139) - consistent with a higher overall
 * reflectivity - but did NOT measure a higher highlight-minus-shadow
 * CONTRAST at this fixed sample distance: contrast was about equal for
 * `circle` (43 vs 47) and LOWER for `metal` on `angle` (55 vs 75) and
 * `softRound` (56 vs 76 in magnitude). This does not confirm the "narrower,
 * sharper specular falloff" story this module's `specularConstant`/
 * `specularExponent` tuning assumes; a plausible explanation is that a real
 * metal specular peak sits closer than 0.15in to the edge, so a fixed-offset
 * sample already reads past it into a brighter but flatter region - but that
 * is inference from this one campaign, not a second confirmed measurement at
 * a different offset. A live render-vs-COM check (`visual-3d-bevel-lighting
 * .ts`'s module doc table) found this module's `metal` numbers give a mixed
 * result: `matte` improved clearly over the old box-shadow approach (56.3 ->
 * 34.8 mean error) while `metal` did not (61.2 -> 59.7, and `metal`/`circle`
 * specifically got WORSE, 54.9 -> 80.1) - the constants below were therefore
 * flagged UNVALIDATED for `metal`, and `metal`/`circle` was ROUTED to the
 * legacy box-shadow model (`visual-3d-bevel-lighting-routing.ts`). The other
 * materials are positioned between/around the `matte`/`metal` anchors by
 * category (glossy plastics near `metal` but softer, matte/powder variants
 * near `matte`), not independently COM-measured at all.
 *
 * RESOLVED for `metal`/`circle` (2026-09, the bevel-profile cross-section
 * campaign, `visual-3d-bevel-lighting-tables.ts`'s `BEVEL_PROFILE_HEIGHT_MAP`
 * doc comment): re-fitting `circle`'s profile-table entry against real COM
 * cross-section data (unrelated to material tuning) changed
 * `surfaceScaleFactor` from 1 to 0.65, and with these SAME `metal` constants
 * (unchanged from the paragraph above) that alone brought `metal`/`circle`'s
 * mean error to 39.5 against the SAME 54.9 baseline - confirmed against
 * fresh COM ground truth AND an actual headless-Chromium rasterisation of
 * the real filter chain (not just the closed-form model this module's own
 * campaigns otherwise used), so `metal`/`circle` no longer routes; see
 * `visual-3d-bevel-lighting-routing.ts`'s doc comment for the numbers and a
 * separate, NOT-landed attempt at fixing the flat-interior specular
 * saturation defect below.
 */
export declare const MATERIAL_LIGHTING: {
    matte: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    warmMatte: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    powder: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    translucentPowder: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    plastic: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    clear: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    softEdge: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    dkEdge: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    softmetal: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    metal: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
        specularElevationCapDeg: number;
    };
    flat: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    legacyMatte: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    legacyPlastic: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    legacyMetal: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
    legacyWireframe: {
        diffuseConstant: number;
        specularConstant: number;
        specularExponent: number;
        lightingColor: string;
        surfaceScaleMultiplier: number;
    };
};
export declare function getMaterialLighting(material: string | undefined): MaterialLighting;
