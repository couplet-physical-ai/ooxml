import type { PicturePlacement, ShapeSpec } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type EditorState } from 'prosemirror-state';
import type { FloatBox, FloatHandle } from './print-float-geometry.js';
export interface Located {
    pos: number;
    node: ProseMirrorNode;
    blockId: string;
    index: number;
}
/**
 * A float as the layout counts them (`paragraphFloats`): anchored with media bytes, a shape, a
 * chart, SmartArt or ink.
 */
export declare const countsAsFloat: (node: ProseMirrorNode) => boolean;
/**
 * A float the page can select and move: an anchored picture with media bytes, a shape or a chart.
 * SmartArt and legacy ink are drawn on the page but not moved there, since their saved markup keeps
 * its position.
 */
export declare const isFloat: (node: ProseMirrorNode) => boolean;
/** Whether a float is a drawing shape or text box rather than a picture. */
export declare const isShapeFloat: (node: ProseMirrorNode) => boolean;
/** The shape spec of a float, when it is a shape. */
export declare function shapeSpecOf(node: ProseMirrorNode): ShapeSpec | undefined;
/** The float `index` of a paragraph, in run order. */
export declare function locateFloat(doc: ProseMirrorNode, blockId: string, index: number): Located | undefined;
/** The floating object a node selection holds, with its paragraph id and index. */
export declare function selectedFloat(state: Pick<EditorState, 'selection' | 'doc'>): Located | undefined;
export declare function floatAtPosition(doc: ProseMirrorNode, pos: number): Located | undefined;
export declare const number: (value: string | undefined) => number;
export declare function boxOf(element: HTMLElement): FloatBox;
export declare function place(element: HTMLElement, box: FloatBox): void;
/** The next stacking height in this story, including anchors without an explicit height. */
export declare function nextFloatHeight(doc: ProseMirrorNode): number;
export declare const CURSORS: Record<FloatHandle, string>;
export declare function parsePlacement(value: unknown): PicturePlacement | undefined;
