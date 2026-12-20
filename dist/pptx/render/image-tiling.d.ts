/**
 * `a:blipFill/a:tile`: a picture painted as a repeating TEXTURE rather than one
 * stretched copy.
 *
 * ECMA-376 §20.1.8.58 gives the tile four independent knobs, all of which core
 * parses onto the element (`PptxHandlerRuntimePictureParsing` /
 * `PptxHandlerRuntimeShapeImageFill`):
 *
 *  - `@sx` / `@sy` - per-tile scale as a percentage of the source size.
 *  - `@tx` / `@ty` - the tile origin's offset (EMU; core converts to px).
 *  - `@algn`       - which point of the fill rectangle the tile grid is
 *                    anchored to (9 `ST_RectAlignment` values).
 *  - `@flip`       - mirror alternate tiles (`x` / `y` / `xy`).
 *
 * Only React rendered any of it; the other four bindings sent every picture
 * through `getImageFitStyle` and therefore drew a tiled texture (wood grain, a
 * hatch photo, a logo watermark) as ONE stretched copy. The logic is pure CSS
 * arithmetic with no framework in it, so it lives here and each binding only has
 * to pick the tiled branch in its picture template.
 *
 * @module render/image-tiling
 */
import type { PptxElement, PptxImageLayout } from 'ooxml-core/pptx';
import type { CssStyleMap } from './element-style-transform.js';
import type { NativeImageSize } from './image-native-size.js';
/**
 * Whether this element paints its bitmap as a repeating tile.
 *
 * Any `a:tile` attribute that survived parsing is taken as proof of the tile
 * element itself: `<a:tile flip="xy"/>` and `<a:tile algn="tl"/>` are legal and
 * carry no scale, and gating on `@sx`/`@sy` alone (as React did) rendered those
 * as a single stretched copy.
 */
export declare function isImageTiled(element: PptxElement): boolean;
/**
 * Bake `a:tile/@flip` into a single composite tile.
 *
 * CSS `background-repeat` cannot mirror alternate tiles, so the mirror is baked
 * into the tile itself: an inline SVG lays out 2 (`x` / `y`) or 4 (`xy`)
 * mirrored copies of the source, and that composite then repeats seamlessly -
 * each neighbour is the mirror of the last, exactly as PowerPoint tiles it.
 *
 * The source must be an embeddable `data:` URI: an SVG loaded as a `data:`
 * background has an opaque origin and cannot reference `blob:`/`http:` hrefs, so
 * for those sources this returns `undefined` and the caller keeps plain
 * (non-mirrored) repetition.
 *
 * @param src        - The tile image source (must start with `data:`).
 * @param flip       - Tile flip mode (`x` / `y` / `xy`).
 * @param scaleX     - Per-tile horizontal size as a percentage (e.g. 100 = 100%).
 * @param scaleY     - Per-tile vertical size as a percentage.
 * @param nativeSize - The source's native pixel size, when known (see
 *                     `image-native-size.ts`). When supplied, the doubled
 *                     tile is sized in absolute pixels (native size x scale)
 *                     per ECMA-376 §20.1.8.58, instead of a percentage of the
 *                     CONTAINER, which is the wrong reference frame.
 * @returns The composite `backgroundImage` + doubled `backgroundSize`, or
 *          `undefined` when no mirror applies / the source is not embeddable.
 */
export declare function buildMirrorTiledBackground(src: string, flip: 'x' | 'y' | 'xy', scaleX: number, scaleY: number, nativeSize?: NativeImageSize): {
    backgroundImage: string;
    backgroundSize: string;
} | undefined;
/**
 * The CSS that paints a tiled picture, or `undefined` when the element is not
 * tiled.
 *
 * Returned as a full-size background layer, because a repeating fill cannot be
 * expressed on an `<img>`: the binding renders a `<div>` carrying this style in
 * place of the `<img>` it would otherwise emit.
 *
 * @param element    - The tiled picture element.
 * @param nativeSize - The picture's native (unscaled) pixel size, from
 *                     `image-native-size.ts`'s runtime probe, when a binding
 *                     has one available. Per ECMA-376 §20.1.8.58, `@sx`/`@sy`
 *                     are a percentage of the picture's OWN native size, not
 *                     of the box painting it, so passing this in switches the
 *                     tile to an absolute-pixel `backgroundSize` in the
 *                     correct reference frame. Omitted (or not yet resolved),
 *                     this falls back to today's container-relative
 *                     percentage so nothing regresses for a caller that
 *                     cannot supply it yet.
 */
export declare function getImageTilingStyle(element: PptxElement, nativeSize?: NativeImageSize): CssStyleMap | undefined;
/** The tile placement fields of a picture or of a shape's picture fill. */
export type PictureTileFields = Pick<PptxImageLayout, 'tileOffsetX' | 'tileOffsetY' | 'tileScaleX' | 'tileScaleY' | 'tileFlip' | 'tileAlignment'>;
/**
 * The background CSS of a picture `src` tiled by `tile` (the `a:tile`
 * fields), shared by tiled pictures and tiled picture fills of shapes. Without
 * the native size the scale falls back to a share of the box; `unscaledAuto`
 * keeps the picture's own size (`auto`) for a tile with no scale at all, as a
 * shape's picture fill always painted.
 */
export declare function getPictureTileCss(tile: PictureTileFields, src: string | undefined, nativeSize?: NativeImageSize, unscaledAuto?: boolean): CssStyleMap;
//# sourceMappingURL=image-tiling.d.ts.map