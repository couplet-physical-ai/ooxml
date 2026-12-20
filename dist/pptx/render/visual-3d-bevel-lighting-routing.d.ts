/**
 * Legacy `box-shadow` routing for a `material`/profile combination the SVG
 * lighting filter cannot beat.
 *
 * Split out of `visual-3d-bevel-lighting.ts` to keep that file under the
 * repo's ~300 LOC guideline.
 *
 * @module render/visual-3d-bevel-lighting-routing
 */
/**
 * Whether a `material`/`profile` combination is routed to the legacy
 * `box-shadow` bevel model instead of the SVG lighting filter.
 */
export declare function isRoutedToLegacyBevelShadow(material: string | undefined, profile: string): boolean;
