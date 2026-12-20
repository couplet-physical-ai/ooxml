import { type OutlineEntry } from 'ooxml-core/docx/ui';
import { Plugin, PluginKey } from 'prosemirror-state';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { DecorationSet } from 'prosemirror-view';
export interface OutlineProjection {
    entries: OutlineEntry[];
    visible: boolean[];
    decorations: DecorationSet;
    collapsed: ReadonlySet<string>;
}
export declare const outlineKey: PluginKey<OutlineProjection>;
export declare function deleteCollapsedOutlineBranches(state: EditorState): Transaction | undefined;
export declare function outlineSelectionPlugin(project: (doc: EditorState['doc']) => OutlineProjection): Plugin<OutlineProjection>;
