import type { DrawingBox } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
export declare function drawingGeometry(core: EditorCore, view: EditorView, pos: number): {
    box: import("./print-float-geometry.js").FloatBox;
    origins: {
        x: number;
        y: number;
    };
    paragraphY: number;
    margins: DrawingBox;
    pageBox: DrawingBox;
    sheet: HTMLElement;
} | undefined;
