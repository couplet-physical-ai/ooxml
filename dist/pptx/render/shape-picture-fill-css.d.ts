/**
 * The CSS background a shape's picture or texture fill paints with
 * (`ShapeStyle.fillMode === 'image'`), honouring its layout
 * (`ShapeStyle.fillImageLayout`): a tiled fill (`a:tile`) repeats the picture
 * with the tile's offset, scale, alignment and mirror, as tiled pictures do
 * (`image-tiling.ts`); a stretched fill (`a:stretch/a:fillRect`) stretches it
 * into the box inset by its signed offsets.
 *
 * A tile's scale is a share of the picture's own size, so the first paint
 * starts decoding the picture to learn it and later paints use it; until then
 * the scale falls back to a share of the box.
 *
 * @module render/shape-picture-fill-css
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
/** The background properties of a picture fill. */
export interface ShapePictureFillCss {
    backgroundColor: string;
    backgroundImage: string;
    backgroundRepeat: string;
    backgroundSize: string;
    backgroundPosition?: string;
}
/**
 * The background of picture `url` filling `style`'s shape, a box of `width` x
 * `height` px (when known, the stretch offsets are placed in px).
 */
export declare function shapePictureFillCss(style: Pick<ShapeStyle, 'fillImageMode' | 'fillImageLayout'>, url: string, box?: {
    width?: number | undefined;
    height?: number | undefined;
}): ShapePictureFillCss;
//# sourceMappingURL=shape-picture-fill-css.d.ts.map