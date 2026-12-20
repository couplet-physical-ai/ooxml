/**
 * `animation-strips-reveal`: the Strips entrance/exit (`presetID` 18,
 * `p:animEffect filter="strips(<dir>)"`) as a diagonal corner-to-corner
 * mask sweep.
 *
 * Ground truth (PowerPoint 365, COM `AddEffect(msoAnimEffectStrips)` then
 * `Presentation.CreateVideo` at 62.5 fps, frame-diffed on a 200x200 red
 * rectangle): the reveal starts at ONE corner and sweeps linearly to the
 * opposite corner along the diagonal. The token names the TRAVEL direction,
 * so `downLeft` starts at the top-right corner, `upLeft` at the bottom-right,
 * `downRight` at the top-left and `upRight` at the bottom-left
 * (`presetSubtype` 12 / 9 / 6 / 3 respectively). The sweep front sits at the
 * effect's linear progress (half-coverage at 50%), and the leading edge is a
 * soft band about 1/8 of the corner-to-corner distance wide (PowerPoint draws
 * that band as a 16x16 staircase of cells; this mask draws it as a smooth
 * ramp). The exit form plays the same sweep time-reversed: the hidden region
 * grows from the END corner back toward the start corner.
 *
 * The mask is one `linear-gradient(to <corner>)` image sized 3x the element
 * on both axes; only `mask-position` animates, which browsers interpolate
 * smoothly, and the "magic corner" gradient keeps the isolines parallel to
 * the element's own diagonal for any aspect ratio.
 *
 * @module render/animation-strips-reveal
 */
/** A `strips(<token>)` filter subtype: the direction the sweep travels. */
export type StripsDirection = 'downLeft' | 'upLeft' | 'downRight' | 'upRight';
/** Soft leading-band width, as a fraction of the corner-to-corner travel. */
export declare const STRIPS_BAND = 0.125;
/** `presetSubtype` codes PowerPoint writes for each Strips direction (COM-verified). */
export declare const STRIPS_SUBTYPE_TO_DIRECTION: Readonly<Record<number, StripsDirection>>;
/** PowerPoint's default Strips direction (`AddEffect` with no Direction set). */
export declare const DEFAULT_STRIPS_DIRECTION: StripsDirection;
/** Narrow a filter subtype token to a {@link StripsDirection}. */
export declare function isStripsDirection(token: string | undefined): token is StripsDirection;
/**
 * `mask-position` that puts the sweep front (the band's midline) at `front`,
 * where `front` is the distance from the start corner along the diagonal as a
 * fraction of the corner-to-corner travel (0 = start corner, 1 = far corner).
 *
 * Derivation: with the image `k` times the element and positioned at
 * `(px, py)`, a magic-corner gradient's parameter at an element point whose
 * diagonal distance is `d` is `s = (2d + (k - 1)(qx + qy)) / 2k`, where `qx`
 * is `px` (left start) or `1 - px` (right start), likewise `qy`. The band is
 * centred on `s = 0.5`, so `qx = qy = (k - 2 front) / (2 (k - 1))`.
 */
export declare function stripsMaskPosition(direction: StripsDirection, front: number): string;
/** Sweep front for a linear progress `p` (0-1): fully hidden at 0, fully shown at 1. */
export declare function stripsFrontAt(progress: number): number;
/** Kebab-case declarations for the Strips mask at a linear reveal progress (0-1). */
export declare function stripsDecl(direction: StripsDirection, progress: number): string;
/** CamelCase inline-style map for a Strips entrance's HIDDEN state. */
export declare function stripsInitialStyle(direction: StripsDirection): Record<string, string | number>;
/** Every Strips keyframe name, by direction and class. */
export type StripsEffectName = 'stripsInDownLeft' | 'stripsInUpLeft' | 'stripsInDownRight' | 'stripsInUpRight' | 'stripsOutDownLeft' | 'stripsOutUpLeft' | 'stripsOutDownRight' | 'stripsOutUpRight';
/** The Strips effect name for a direction and class. */
export declare function stripsEffectName(direction: StripsDirection, isExit: boolean): StripsEffectName;
/**
 * Resolve the Strips direction from the filter subtype token (the literal
 * PowerPoint pairs with every Strips preset), falling back to the numeric
 * `presetSubtype`, then to PowerPoint's own default.
 */
export declare function resolveStripsDirection(filterSubtype: string | undefined, presetSubtype: number | undefined): StripsDirection;
/** Static `@keyframes` for every Strips direction, entrance and exit. */
export declare const STRIPS_KEYFRAME_DEFINITIONS: Record<StripsEffectName, string>;
/**
 * Redirect a default Strips effect name (`stripsInDownLeft` /
 * `stripsOutDownLeft`, what the preset tables map `presetID` 18 to) onto the
 * animation's own direction. Any other effect name is returned unchanged.
 */
export declare function redirectStripsEffect<T extends string>(effect: T | undefined, filter: {
    family: string;
    subtype?: string;
} | undefined, presetSubtype: number | undefined): T | StripsEffectName | undefined;
/** The travel direction a Strips ENTRANCE effect name encodes, or `undefined`. */
export declare function stripsEntranceDirection(effect: string): StripsDirection | undefined;
//# sourceMappingURL=animation-strips-reveal.d.ts.map