import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Decoration, DecorationSet } from 'prosemirror-view';
export type TagEdge = 'start' | 'end';
export declare function contentControlTagWidgets(doc: ProseMirrorNode): DecorationSet;
/** Inline edges can share a document position while keeping distinct DOM sides. */
export declare function inlineTagsAt(widgets: DecorationSet, pos: number): Decoration[];
export declare function widgetsWithCaretInside(doc: ProseMirrorNode, widgets: DecorationSet, pos: number, edge: TagEdge): DecorationSet;
