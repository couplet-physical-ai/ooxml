import type { MaybeRefOrGetter, ShallowRef } from 'vue';
import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { type EditorCollaboration, type EditorCollaborationState } from './controller.js';
/**
 * Collaboration of the editor behind a template ref: a readonly `state` ref with `join`, `leave`
 * and `reconnect`. Unmounting the calling component does not leave the room.
 */
export declare function useEditorCollaboration<O extends object = CollaborationOptions>(target: MaybeRefOrGetter<unknown>): Pick<EditorCollaboration<O>, 'join' | 'leave' | 'reconnect'> & {
    readonly state: Readonly<ShallowRef<EditorCollaborationState>>;
};
