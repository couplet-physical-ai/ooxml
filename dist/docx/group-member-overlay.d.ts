import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Decoration, EditorView } from 'prosemirror-view';
export interface GroupMemberOverlay {
    element: HTMLElement;
    /** Draws the frame for the member the decorations name, or hides it. */
    update(node: ProseMirrorNode, decorations: readonly Decoration[]): void;
    /** Whether the event belongs to the overlay (ProseMirror leaves it alone). */
    owns(event: Event): boolean;
}
export declare function createGroupMemberOverlay(view: EditorView, dom: HTMLElement, getPos: () => number | undefined, isSelected: () => boolean): GroupMemberOverlay;
