import { type GroupMemberBox, type GroupMemberChange, type GroupShapeChild, type ShapeSpec } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import { type EditorView } from 'prosemirror-view';
interface MemberRef {
    pos: number;
    index: number;
}
export declare const groupMemberKey: PluginKey<MemberRef | null>;
export interface SelectedGroupMember extends MemberRef {
    node: ProseMirrorNode;
    /** The group. */
    group: ShapeSpec;
    member: GroupShapeChild;
    /** The member's box in the group's drawn pixels. */
    box: GroupMemberBox;
    size: {
        widthPx: number;
        heightPx: number;
    };
}
/** The group member selected on its own, if any. */
export declare function selectedGroupMember(state: EditorState): SelectedGroupMember | undefined;
/** Selects the member at `index` of the group at `pos` (the group stays node-selected), or none. */
export declare function selectGroupMember(view: EditorView, pos: number, index: number | undefined): void;
/** Changes the selected member; false when no member is selected or the document is read-only. */
export declare function editSelectedMember(view: EditorView, change: GroupMemberChange): boolean;
/** Deletes the selected member; the last member deletes the whole drawing, as in Word. */
export declare function deleteSelectedMember(view: EditorView): boolean;
export declare function groupMemberPlugin(): Plugin<MemberRef | null>;
export {};
