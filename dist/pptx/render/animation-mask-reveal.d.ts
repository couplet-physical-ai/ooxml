/**
 * `animation-mask-reveal`: CSS `mask`-based reveal states for the clip family
 * of entrance/exit effects (wipe, peek, blinds, split, box, random bars).
 *
 * These effects used to animate `clip-path: inset(...)`, but the element
 * container ALSO carries its shape geometry as a `clip-path` (a parallelogram,
 * a freeform outline, an image crop). A CSS animation's `clip-path` keyframe
 * REPLACES that inline geometry for the whole animation, so a thin diagonal
 * stripe wiped in as its full BOUNDING BOX: a huge filled rectangle "blob"
 * until the animation ended. A CSS `mask` composites WITH `clip-path` instead
 * of replacing it, so the reveal sweeps the actual painted shape.
 *
 * Each reveal is a hard-stop gradient mask sized at 2x the element on the
 * travel axis; only `mask-position` animates between the hidden and shown
 * states, which browsers interpolate smoothly.
 *
 * @module render/animation-mask-reveal
 */
import type { BlindsDirection, CheckerboardDirection, RandomBarsDirection } from './animation-presets-subtypes.js';
/** The edge a reveal grows FROM (the first part of the element to appear). */
export type RevealEdge = 'left' | 'right' | 'top' | 'bottom';
/**
 * Non-directional reveal shapes. `mask-size` animates instead of the position:
 *  - `splitHorizontalIn`: two bands growing from the top + bottom edges inward.
 *  - `splitHorizontalOut`: one centred band growing outward vertically.
 *  - `splitVerticalIn`: two bands growing from the left + right edges inward.
 *  - `splitVerticalOut`: one centred band growing outward horizontally.
 *  - `boxOut`: one centred rectangle growing outward on both axes.
 *  - `circleOut`: one centred circle growing outward on both axes (the Circle
 *    entrance/exit preset's iris-style reveal).
 *  - `diamondOut`: one centred diamond (rotated square) growing outward on
 *    both axes, for the `diamond` SMIL filter family.
 *  - `plusOut`: a horizontal bar and a vertical bar, both centred, growing
 *    outward simultaneously; their union traces a cross/plus shape from a
 *    point at centre to full coverage, for the `plus` SMIL filter family.
 */
export type MaskRevealShape = 'splitHorizontalIn' | 'splitHorizontalOut' | 'splitVerticalIn' | 'splitVerticalOut' | 'boxOut' | 'circleOut' | 'diamondOut' | 'plusOut';
/** Kebab-case declaration list for a directional wipe keyframe stop. */
export declare function maskEdgeDecl(edge: RevealEdge, phase: 'hidden' | 'shown'): string;
/** Kebab-case declarations for a partially swept directional wipe (0..1). */
export declare function maskEdgePartialDecl(edge: RevealEdge, revealedFraction: number): string;
/** Kebab-case declaration list for a size-animated (split / box) stop. */
export declare function maskShapeDecl(shape: MaskRevealShape, phase: 'hidden' | 'shown'): string;
/**
 * CamelCase inline-style map for a directional wipe's HIDDEN state, used to
 * pre-seed an element before its entrance plays (mirrors the keyframe `from`).
 */
export declare function maskEdgeInitialStyle(edge: RevealEdge): Record<string, string | number>;
/** CamelCase inline-style map for a split / box reveal's HIDDEN state. */
export declare function maskShapeInitialStyle(shape: MaskRevealShape): Record<string, string | number>;
/** Kebab-case declarations for a Blinds reveal (8 parallel bands) at a given fraction (0-1). */
export declare function blindsDecl(direction: BlindsDirection, revealedFraction: number): string;
/**
 * Kebab-case declarations for a Random Bars reveal (16 thinner parallel
 * bands) at a given fraction (0-1). See {@link bandRevealDecl}'s doc for why
 * this is a directional band sweep rather than a genuinely randomised one.
 */
export declare function randomBarsBandDecl(direction: RandomBarsDirection, revealedFraction: number): string;
/**
 * Kebab-case declarations for a tiled checkerboard reveal at a given
 * fraction (0-1), swept along `direction` ('across' = left-to-right, 'down'
 * = top-to-bottom).
 *
 * Two identical 45deg diagonal-gradient tiles, offset by half a cell, union
 * (`mask-composite: add`, the default combine mode) into solid alternating
 * squares - the same construction commonly used for a checkerboard CSS
 * background, applied here as a mask instead of a paint. A third mask layer
 * (a plain directional wipe) then INTERSECTS that checkerboard shape, so
 * only the squares within the swept region are visible.
 */
export declare function checkerboardDecl(direction: CheckerboardDirection, revealedFraction: number): string;
/**
 * Kebab-case declarations for a Wheel reveal at a given fraction (0-1):
 * `spokeCount` pie-slice sectors, all growing simultaneously from their
 * shared leading edge, via a hard-stop `repeating-conic-gradient`. Matches
 * PowerPoint's "Spokes" Effect Option (1, 2, 3, 4, or 8; see
 * `resolveWheelSpokeCount` in `animation-presets-subtypes.ts`).
 */
export declare function wheelDecl(spokeCount: number, revealedFraction: number): string;
//# sourceMappingURL=animation-mask-reveal.d.ts.map