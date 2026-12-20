/**
 * The picture or texture fill fields of the Fill section: Tile picture as
 * texture (the Stretch / Tile select), the tile's Offset X/Y, Scale X/Y,
 * Alignment and Mirror type (`a:tile tx ty sx sy algn flip`), and the stretch
 * offsets (`a:stretch/a:fillRect`), read from and written to
 * `ShapeStyle.fillImageLayout`.
 *
 * Offsets show in points as PowerPoint's pane does (the model keeps px);
 * scales and stretch offsets in percent.
 *
 * @module render/inspector/shape-fill-picture-fields
 */
import type { PptxImageLayout, ShapeStyle } from 'ooxml-core/pptx';
import type { InspectorFieldDescriptor } from './inspector-field-model.js';
import type { ShapeFillTarget } from './shape-fill-fields.js';
type PictureField = InspectorFieldDescriptor<ShapeFillTarget, Partial<ShapeStyle>>;
/** The tile a picture fill gets when it starts tiling (PowerPoint's defaults). */
export declare const DEFAULT_PICTURE_TILE: PptxImageLayout;
/**
 * The style change that makes the picture fill tile or stretch. Tiling starts
 * from PowerPoint's defaults (keeping tile fields already set) and drops the
 * stretch offsets; stretching drops the tile fields.
 */
export declare function pictureFillModeChange(style: ShapeFillTarget, mode: 'stretch' | 'tile'): Partial<ShapeStyle>;
/** The picture fill's fields, in the pane's order. */
export declare const SHAPE_PICTURE_FILL_FIELDS: readonly PictureField[];
export {};
//# sourceMappingURL=shape-fill-picture-fields.d.ts.map