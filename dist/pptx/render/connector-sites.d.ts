/**
 * Connection-site resolution for connectors: where on a shape a connector end
 * may bind, in slide-ready coordinates. Pure (no framework imports).
 *
 * Split out of `connector-reroute.ts`, which re-exports everything here so the
 * historical import path keeps working. Consumed by the reroute, connector
 * authoring, the endpoint-drag helpers and every binding's site overlay, so a
 * site means the same place to all of them.
 *
 * @module render/connector-sites
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** A single connection site on a shape's bounding box (element-local coords). */
export interface ConnectionSite {
    x: number;
    y: number;
    index: number;
}
/**
 * Compute connection sites for a rectangular bounding box. Returns the four
 * edge midpoints in element-local coordinates: top, right, bottom, left.
 *
 * This is the fallback used for shapes whose real connection sites are
 * unknown (preset shapes without a parsed `a:cxnLst`).
 */
export declare function getConnectionSites(width: number, height: number): ConnectionSite[];
/** The frame fields that place a connection site on the slide. */
export type ConnectionSiteFrame = Pick<PptxElement, 'width' | 'height' | 'rotation' | 'flipHorizontal' | 'flipVertical'>;
/**
 * Carry a site from the shape's UNROTATED box into the frame the shape is
 * actually drawn in: flip about the box centre (`a:xfrm/@flipH`, `@flipV`),
 * then rotate about it by `@rot` (degrees, clockwise on screen), the same
 * order `getElementOrientationMatrix` composes for text. The result is still
 * relative to the frame origin, so `shape.x + site.x` is the on-slide point.
 *
 * Without this every consumer attached a connector to where the site WOULD be
 * if the shape were upright: on a 90-degree-rotated rectangle the "top" site
 * sat in mid-air a half-width away from the edge it belongs to, and the site
 * dots the overlay draws for the drag were in the same wrong place.
 */
export declare function transformConnectionSite(site: ConnectionSite, frame: ConnectionSiteFrame): ConnectionSite;
/**
 * Resolve the connection sites of a shape element relative to its frame
 * origin, with the shape's own flip and rotation applied (see
 * {@link transformConnectionSite}) so `shape.x + site.x` / `shape.y + site.y`
 * is where the site sits on the slide.
 *
 * When the shape carries typed custom-geometry connection sites (parsed from
 * `a:custGeom/a:cxnLst/a:cxn`), each `a:pos` formula is evaluated against the
 * shape's path coordinate space and scaled to the element's pixel box, so a
 * connector referencing `stCxn/@idx` on a non-rectangular shape attaches near
 * the real site rather than collapsing to an edge midpoint. Shapes with no
 * known sites fall back to the four edge midpoints.
 */
export declare function getShapeConnectionSites(shape: PptxElement): ConnectionSite[];
/**
 * The same sites as {@link getShapeConnectionSites} in the shape's upright,
 * unflipped box: what `a:cxnLst` literally describes, before the frame
 * transform. For callers that draw inside the shape's own (already
 * transformed) coordinate system.
 *
 * Resolution order: an authored `a:custGeom/a:cxnLst` wins when present (each
 * `a:pos` formula evaluated against the shape's own path coordinate space and
 * scaled to the element's pixel box). Otherwise a PRESET shape consults
 * {@link getPresetConnectionSites} (ECMA-376's own `cxnLst` for that preset,
 * evaluated with the shape's `a:avLst` adjustments), so a
 * `triangle`/`chevron`/`pentagon`/... attaches near its real sites instead of
 * collapsing to an edge midpoint. Shapes with no known sites at all fall back
 * to the four edge midpoints.
 */
export declare function getUnrotatedShapeConnectionSites(shape: PptxElement): ConnectionSite[];
//# sourceMappingURL=connector-sites.d.ts.map