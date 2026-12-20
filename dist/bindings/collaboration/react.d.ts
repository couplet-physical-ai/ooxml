import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { type ReactFollowTarget } from '../follow/react.js';
import { type EditorCollaboration, type EditorCollaborationState } from './controller.js';
/**
 * Collaboration of the editor behind `ref`: the state with `join`, `leave` and `reconnect`, which
 * keep their identity. Unmounting the calling component does not leave the room.
 */
export declare function useEditorCollaboration<O extends object = CollaborationOptions>(ref: ReactFollowTarget): EditorCollaborationState & Pick<EditorCollaboration<O>, 'join' | 'leave' | 'reconnect'>;
