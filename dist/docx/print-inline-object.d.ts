import type { EditorView } from 'prosemirror-view';
/** Selects the inline picture under `target`; false when the press is not on one. */
export declare function selectInlineObject(view: EditorView, target: EventTarget | null, position: (blockId: string, offset: number) => number | undefined): boolean;
