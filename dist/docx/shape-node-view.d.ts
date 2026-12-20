import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Decoration, EditorView, NodeView } from 'prosemirror-view';
import type { DocumentModel, ThemeCatalog } from 'ooxml-core/docx';
import type { PictureMedia } from './picture-paint.js';
export declare function shapeNodeView(initial: ProseMirrorNode, view: EditorView, getPos: () => number | undefined, theme: () => ThemeCatalog | undefined, model?: () => DocumentModel | undefined, media?: PictureMedia, initialDecorations?: readonly Decoration[]): NodeView;
