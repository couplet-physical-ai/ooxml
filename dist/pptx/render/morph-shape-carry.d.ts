/**
 * A resizing shape's GEOMETRY carried the way PowerPoint's Morph carries it.
 *
 * Every morphing element travels on a FLIP journey: it is painted at one end's
 * box and scaled onto the other's. That is exact for a picture, but not for a
 * vector shape, whose outline, corner radii and adjustment handles are a
 * function of its box. Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p,
 * Morph by object, 2 s), PowerPoint interpolates the shape's rendered geometry
 * in BOX-NORMALISED coordinates and maps it onto the interpolated box:
 *
 *  - a rounded rectangle with a 6 pt (8 px) outline growing from 60 x 60 pt to
 *    480 x 240 pt keeps no fixed stroke width: its vertical edges read 8, 9.6,
 *    13.1, 16.1, 18.0, 18.6, 18.0, 16.8, 14.9, 12.5, 10.2, 8.4, 7.8 px
 *    across the morph and its horizontal ones 8 to 12.0 and back;
 *    `W(p) * lerp(w / W0, w / W1, p)` predicts every one of those within
 *    0.3 to 0.6 px (`H(p) * lerp(w / H0, w / H1, p)` within 0.4 px). One
 *    solid stroke, never two crossfading;
 *  - the same shape growing only 1.4x (300 x 120 to 420 x 180 pt) therefore
 *    keeps its outline within 0.3 px of 8 px on every frame;
 *  - an adjustment change (a rounded rectangle's corner 0.05 -> 0.5, an
 *    arrow's shaft and head 0.3 -> 0.7 / 0.9) morphs as one outline whose
 *    vertices move linearly, never a dissolve.
 *
 * Our journey scaled the INCOMING shape, so its geometry was the incoming
 * one's for the whole flight: the outline was `w * W(p) / W1` (1.1 px instead
 * of 8 at the start of the grow) and the corners the final ones, stretched.
 *
 * This module bakes the measured model onto the element's own nodes, in the
 * element's LOCAL frame (the box the journey scales):
 *
 *  - a rounded rectangle's `border-radius` lerps between the two normalised
 *    radii, on the journey's own two frames (linear in eased progress);
 *  - a clipped preset's `clip-path` is re-evaluated per stop;
 *  - the outline path (`[data-pptx-outline] path`) gets a `d` per stop and a
 *    `transform: scale(ax, ay)` that undoes the journey's anisotropic scale on
 *    its stroke, so the stroke is `lerp(w0 / W0, w1 / W1, p)` of the box on
 *    each axis, as measured.
 *
 * Both halves of a pair get the same geometry, so a dissolving pair's ghost
 * and incoming half stay on top of each other.
 *
 * @module render/morph-shape-carry
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** Which half of a pair a carry is painted on: its box is the local frame. */
export type MorphCarryHalf = 'from' | 'to';
/** What a carry adds to one half. */
export interface MorphShapeCarry {
    /** Declarations for the half's container at the start (`from`) and end (`to`) of the morph. */
    readonly startDeclarations: readonly string[];
    readonly endDeclarations: readonly string[];
    /** Baked `clip-path` keyframes body for the container, when the preset is clipped. */
    readonly clipKeyframes?: string;
    /** Baked keyframes body for the outline path, when the outline is carried. */
    readonly outlineKeyframes?: string;
    /**
     * Baked keyframes bodies for the strands of a compound outline, one per
     * strand in paint order (each strand is a `<path>` of the overlay).
     */
    readonly outlineStrandKeyframes?: readonly string[];
    /**
     * Baked keyframes body for the paths of a freeform painted as a vector in
     * its own path units (`[data-pptx-custom-geometry]`): the geometry per stop.
     */
    readonly customKeyframes?: string;
}
/**
 * Whether a pair is one shape whose geometry changes: its box, its handles,
 * its custom path, or (for a `!!`-named pair, the only kind the matcher lets
 * through, see `morphGeometryBreaksPair`) its preset.
 */
export declare function morphShapeCarryApplies(from: PptxElement, to: PptxElement): boolean;
/**
 * The carry for one half of a pair, in that half's local frame, or `undefined`
 * when the pair is not a resizing or re-handled preset shape.
 */
export declare function buildMorphShapeCarry(from: PptxElement, to: PptxElement, half: MorphCarryHalf): MorphShapeCarry | undefined;
//# sourceMappingURL=morph-shape-carry.d.ts.map