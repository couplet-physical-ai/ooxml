import type { EditorView } from 'prosemirror-view';
/**
 * Maps a Print Layout click (`{ blockId, offset }`, from `print-layout.ts`'s
 * `resolveClick`) back to a ProseMirror document position: finds the
 * paragraph node whose `id` attribute matches, then clamps `offset` into its
 * content. Print Layout resolves the fragment/glyph boundary first; this
 * function clamps it to a valid editor position before focusing the editor.
 */
export declare function moveCursorToBlock(view: EditorView, blockId: string, offset: number): boolean;
