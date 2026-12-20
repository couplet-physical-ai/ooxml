import type { Accessor } from 'solid-js';
import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { type EditorCollaboration, type EditorCollaborationState } from './controller.js';
/**
 * Collaboration of the editor whose handle `target()` holds: a `state` accessor with `join`,
 * `leave` and `reconnect`. Disposing the calling component does not leave the room.
 */
export declare function createEditorCollaboration<O extends object = CollaborationOptions>(target: Accessor<unknown>): Pick<EditorCollaboration<O>, 'join' | 'leave' | 'reconnect'> & {
    readonly state: Accessor<EditorCollaborationState>;
};
