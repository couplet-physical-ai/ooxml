import type { EditorState } from 'prosemirror-state';
export declare function buildShapeFormatPanel(panel: HTMLElement): void;
/** Shows the tab while a shape is selected (switching to it on entry) and fills its controls. */
export declare function syncShapeFormat(toolbar: HTMLElement, state: EditorState, editable: boolean): void;
