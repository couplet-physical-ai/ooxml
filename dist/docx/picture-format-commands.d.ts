import { type EditorState } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { type PictureFormatEdit, type DrawingWrap, type FloatOrigin, type InlineImage } from 'ooxml-core/docx';
import type { CropInsets } from 'ooxml-core/geometry';
import { type PictureEffectPatch } from 'ooxml-core/drawingml';
export declare const VML_CROP_REASON = "Cropping is unavailable for legacy VML pictures.";
export declare const VML_EDIT_REASON = "This edit is unavailable for legacy VML pictures.";
/** Whether `node` is a real picture (not a chart, SmartArt, shape, text box or placeholder). */
export declare function isPictureNode(node: ProseMirrorNode | null | undefined): node is ProseMirrorNode;
/** The selected picture's position, if the selection is on one. */
export declare function selectedPicturePos(state: EditorState): number | undefined;
/** The model fields of a picture node that cropping, its shape and wrapping read and write. */
export declare function pictureOf(node: ProseMirrorNode): InlineImage;
/** The Wrap Text choice that describes a picture node. */
export declare function pictureWrapOf(node: ProseMirrorNode): DrawingWrap;
export declare function formatPictureAt(view: EditorView, pos: number, edit: PictureFormatEdit): boolean;
/** Where an inline picture sits in its paragraph, so it starts floating in the same place. */
export declare function floatOrigin(view: EditorView, pos: number): FloatOrigin;
/** Wrap Text on the picture at `pos` (the selected one by default). */
export declare function setPictureWrap(view: EditorView, wrap: DrawingWrap, at?: number): boolean;
/**
 * Crops the picture at `pos` to `crop` (fractions of the whole picture). `size`, when given, is
 * the shown size after cropping; otherwise the picture keeps its scale, as Word's Crop fields do.
 */
export declare function setPictureCropAt(view: EditorView, pos: number, crop: CropInsets, size?: {
    widthPx: number;
    heightPx: number;
}): boolean;
/** Crop > Crop to Shape: the picture's outline becomes the preset shape. */
export declare function setPictureShapeAt(view: EditorView, pos: number, preset: string): boolean;
/** Crop > Aspect Ratio (`width:height`): the largest centred part with that ratio. */
export declare function cropPictureToAspectAt(view: EditorView, pos: number, ratio: string): boolean;
export declare function setGraphicsFillAt(view: EditorView, pos: number, patch: PictureEffectPatch): boolean;
/** Selects the picture a pointer event landed on, as Word does before showing its menu. */
export declare function selectPictureAt(view: EditorView, target: EventTarget | null): boolean;
