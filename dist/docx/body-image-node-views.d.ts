import type { EditorCore } from './editor-core.js';
export declare function bodyImageNodeViews(core: EditorCore): {
    image: (node: import("prosemirror-model").Node, view: import("prosemirror-view").EditorView, getPos: () => number | undefined, decorations?: readonly import("prosemirror-view").Decoration[]) => import("prosemirror-view").NodeView;
};
