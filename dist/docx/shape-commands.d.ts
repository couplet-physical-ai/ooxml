import { type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { type DrawingWrap, type PicturePlacement, type ShapeSpec } from 'ooxml-core/docx';
import { type SelectedGroupMember } from './group-member-plugin.js';
export interface SelectedShape {
    pos: number;
    spec: ShapeSpec;
    widthPx: number;
    heightPx: number;
    anchored: boolean;
    placement: PicturePlacement | undefined;
    /** The member of the group selected on its own, which the commands below change instead. */
    member?: SelectedGroupMember;
}
/** The shape the selection is on (an image atom that carries a shape), if any. */
export declare function selectedShape(state: EditorState): SelectedShape | undefined;
/** Shape Fill: a `#rrggbb` colour, `none`, or `default` for the theme style's fill. */
export declare function setShapeFill(view: EditorView, value: string): boolean;
/** Shape Outline: a `#rrggbb` colour, `none`, or `default`. Keeps the weight and dash. */
export declare function setShapeOutline(view: EditorView, value: string): boolean;
/** Shape Outline > Weight, in points. */
export declare function setShapeWeight(view: EditorView, points: number): boolean;
export declare function setShapeText(view: EditorView, lines: string[]): boolean;
export declare function setShapeSize(view: EditorView, widthPx?: number, heightPx?: number): boolean;
export type ShapeWrap = DrawingWrap;
/** Wrap Text: the wrapping of the shape, or In Line with Text. */
export declare function setShapeWrap(view: EditorView, wrap: ShapeWrap): boolean;
/** The Wrap Text choice that describes the selected shape. */
export declare function shapeWrapOf(shape: SelectedShape): ShapeWrap;
export interface DrawnRect {
    /** Offset from the left edge of the text column and the top of the paragraph, in CSS pixels. */
    x: number;
    y: number;
    widthPx: number;
    heightPx: number;
    flipH?: boolean;
    flipV?: boolean;
}
/**
 * Places a drawn shape as a floating shape in front of text, anchored to the paragraph holding
 * `pos`, and selects it. Returns whether a shape was inserted.
 */
export declare function insertDrawnShape(view: EditorView, preset: string, pos: number, rect: Partial<DrawnRect> & Pick<DrawnRect, 'x' | 'y'>): boolean;
