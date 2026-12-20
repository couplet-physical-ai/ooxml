import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';
/** The effective font family and size at a text position in the editing view. */
export declare function effectiveFont(state: EditorState, text: ProseMirrorNode, paragraph: ProseMirrorNode, pos: number): {
    family: string;
    size: number;
};
/** Shows the selection's font family and size in the two combo boxes (blank when they differ). */
export declare function syncFontControls(toolbar: HTMLElement, state: EditorState): void;
