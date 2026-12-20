import { type InlineImage } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
export declare function drawingImage(node: ProseMirrorNode | null): InlineImage | undefined;
export declare function runArrange(core: EditorCore, view: EditorView, action: {
    key: string;
    value: string;
}): void;
