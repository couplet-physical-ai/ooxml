/**
 * picture-frame.ts: where a picture's own frame (`p:spPr/a:ln`) and outer
 * shadow (`a:effectLst/a:outerShdw`) are painted, and the box split that lets
 * them show.
 *
 * PowerPoint centres a picture's line on the frame edge, so half of it falls
 * outside the picture, and the outer shadow falls outside it as well. The box
 * that clips the picture's pixels (the `a:srcRect` crop, the picture geometry,
 * the Crop to Shape clip) would cut both. When either is present the clip
 * therefore moves to an inner surface layer, and the box stays unclipped and
 * carries the shadow; the outline overlay (`buildStrokeOutline`) is mounted on
 * the box, beside the surface, and so is the reflection mirror. A picture with
 * neither keeps its clip on the box, so it paints exactly as before.
 *
 * React already paints pictures this way (an unclipped container with the
 * composite shadow, a clipped image surface, and `ShapeEffectOverlay`'s
 * outline); this is the shared decision the other bindings map.
 *
 * @module render/picture-frame
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { CssStyleMap } from './element-style-transform.js';
import type { ElementAnimationState } from './animation-timeline-group.js';
/** The clip a picture box carries when it has no frame. */
export interface PictureClipStyle {
    overflow: 'hidden' | 'visible';
    borderRadius?: string | undefined;
    clipPath?: string | undefined;
}
/** How a binding styles a picture's box and, when it has a frame, its clipped surface. */
export interface PictureFrameLayers {
    /** Spread onto the picture box after the container style. */
    box: CssStyleMap;
    /**
     * Style of the inner layer that holds the picture's pixels (the `<img>`,
     * tile, colour wash and filter defs) and clips them, or `undefined` when
     * the box itself clips them (no frame).
     */
    surface: CssStyleMap | undefined;
}
/** Paint order applies to every surface, including separately animated background paint. */
export declare function getShapeEffectLayerPlacement(element: PptxElement): {
    beforeBody: boolean;
    afterBody: boolean;
};
/** A separately animated paint layer must keep the same effect styling and visibility. */
export declare function getShapeEffectAnimationLayerStyle<T extends object>(element: PptxElement, visualStyle: T, state: ElementAnimationState): {
    [x: string]: string | number;
} & T & {
    opacity?: string | number | undefined;
    clipPath?: string | undefined;
    overflow?: string | undefined;
    position: string;
    inset: string;
    transformOrigin: string;
    visibility: string;
    animation?: string | undefined;
    pointerEvents: string;
};
/** The composite outer shadow a picture casts, or `undefined` without one. */
export declare function getPictureShadowFilter(element: PptxElement): string | undefined;
/** True when the picture paints an outline or an outer shadow past its box. */
export declare function hasPictureFrame(element: PptxElement): boolean;
/**
 * Split a picture's clip between its box and an inner surface.
 *
 * Without a frame the box keeps `clip` exactly as before. With one, the box is
 * unclipped (`overflow: visible`) and carries the shadow `filter`, and `clip`
 * moves to a surface layer that fills the box.
 */
export declare function getPictureFrameLayers(element: PptxElement, clip: PictureClipStyle): PictureFrameLayers;
//# sourceMappingURL=picture-frame.d.ts.map