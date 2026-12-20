import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
export declare function storyDrawings(view: EditorView): {
    pos: number;
    title: string;
    height: number;
    behind: boolean;
}[];
export declare function toggleArrangePane(core: EditorCore, view: EditorView): void;
