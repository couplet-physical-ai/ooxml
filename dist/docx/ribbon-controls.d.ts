import type { EditorState } from 'prosemirror-state';
/** Synchronize the inline-format toggle buttons with the current selection. */
export declare function syncFormatControls(toolbar: HTMLElement, state: EditorState): void;
export declare function syncParagraphControls(toolbar: HTMLElement, state: EditorState): void;
