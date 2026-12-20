import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type EditorState } from 'prosemirror-state';
import { DecorationSet, type EditorView } from 'prosemirror-view';
export declare function isArrangeDrawing(node: ProseMirrorNode | null | undefined): node is ProseMirrorNode;
export declare function drawingPositions(state: EditorState): readonly number[];
export declare function selectDrawing(view: EditorView, pos: number, extend: boolean): void;
export declare function extendsDrawingSelection(event: MouseEvent): boolean;
export declare function selectOnDrawingMouseDown(view: EditorView, event: MouseEvent): boolean;
export declare function secondaryDrawingDecorations(state: EditorState): DecorationSet;
