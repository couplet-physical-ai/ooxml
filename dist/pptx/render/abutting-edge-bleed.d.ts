/**
 * Closing the hairline seam between two abutting filled rectangles.
 *
 * The stage is one `transform: scale()` over slide-pixel boxes, so a shared
 * edge that sits on a whole slide pixel can land inside a device pixel. The
 * browser anti-aliases each box on its own and composites the two partial
 * coverages, so the background shows through that pixel: a light 1px column
 * between two dark panels (issue #141, slide 13). PowerPoint draws the slide
 * as one surface and shows no seam. Moving the boxes to the device grid does
 * not help, because the browser snaps a box's paint to whole LOCAL pixels
 * before the stage scale applies.
 *
 * The fix is local to such a pair: the LOWER box grows by
 * {@link ABUTTING_EDGE_BLEED_PX} under the UPPER one, so the boundary pixel is
 * covered by one primitive of the lower box and the upper box's partial
 * coverage blends over it. The grown strip is only ever painted where an
 * opaque, unrotated rectangle above it hides it, and the lower box's own fill
 * keeps its authored size (see `abutting-edge-bleed-style.ts`), so nothing
 * that is visible changes except the seam.
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
/** How far (slide px) a lower box grows under an abutting upper box. */
export declare const ABUTTING_EDGE_BLEED_PX = 2;
export type AbuttingEdgeSide = 'left' | 'right' | 'top' | 'bottom';
/**
 * One grown side. `color` is the lower fill's colour along that edge when it
 * is uniform there (a solid fill, or a linear gradient running across the
 * edge); absent when the fill runs along the edge, in which case the fill
 * itself extends into the strip.
 */
export interface AbuttingEdgeBleedSide {
    readonly color?: string;
}
/** The sides of one element that grow under an abutting upper box. */
export type AbuttingEdgeBleed = Readonly<Partial<Record<AbuttingEdgeSide, AbuttingEdgeBleedSide>>>;
export interface AbuttingEdgeBleedOptions {
    /** Elements whose box must stay exact (selected or being edited). */
    readonly excludeIds?: ReadonlySet<string>;
    /** Elements that animate: a bleed must never be uncovered mid-effect. */
    readonly animatedIds?: ReadonlySet<string>;
}
/**
 * The elements (by id) that grow under an abutting upper box, for one list
 * painted in order (later paints on top). Empty for nearly every slide.
 */
export declare function resolveAbuttingEdgeBleeds(elements: readonly PptxElement[], options?: AbuttingEdgeBleedOptions): ReadonlyMap<string, AbuttingEdgeBleed>;
/**
 * The bleeds of one slide stage: its template (layout/master) elements painted
 * first, then the slide's own, as every binding stacks them. Elements the
 * slide animates and the excluded ones (the selection) keep their exact box,
 * and a slide entered by Morph keeps every box exact.
 */
export declare function resolveStageEdgeBleeds(templateElements: readonly PptxElement[] | undefined, slide: PptxSlide | undefined, excludeIds?: ReadonlySet<string>): ReadonlyMap<string, AbuttingEdgeBleed>;
/** Ids (element ids and shape ids) that a slide's animations target. */
export declare function slideAnimatedElementIds(slide: PptxSlide | undefined): ReadonlySet<string>;
//# sourceMappingURL=abutting-edge-bleed.d.ts.map