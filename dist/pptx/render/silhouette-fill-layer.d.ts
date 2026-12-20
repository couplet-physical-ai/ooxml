/**
 * The fill of a silhouette shape (see `silhouette-effects`) whose fill is a
 * gradient, pattern or picture: the container's filter paints its shadow and
 * glow from the painted alpha, so the fill must not be clipped on the container.
 * It is a child layer carrying the same CSS background and the clip-path of the
 * geometry; a child's clip applies before the container's filter.
 *
 * @module render/silhouette-fill-layer
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** The camelCase style of the fill layer, to be rendered as an inert absolute child. */
export interface SilhouetteFillLayer {
    readonly style: Readonly<Record<string, string>>;
    /** The same declarations as a `style` attribute value. */
    readonly cssText: string;
}
/** The fill layer of a shape, or `undefined` when its fill is not painted that way. */
export declare function getSilhouetteFillLayer(element: PptxElement): SilhouetteFillLayer | undefined;
//# sourceMappingURL=silhouette-fill-layer.d.ts.map