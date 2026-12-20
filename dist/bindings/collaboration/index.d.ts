import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { type AngularFollow } from '../follow/angular.js';
import { type EditorCollaboration, type EditorCollaborationState } from './controller.js';
export { COLLABORATION_PROP_MESSAGE, createEditorCollaboration, type CollaborationOwner, type EditorCollaboration, type EditorCollaborationState, } from './controller.js';
export { teamsCollaboration, type TeamsCollaborationState } from './teams.js';
export type { FollowController } from '../follow/index.js';
export type { AngularFollow } from '../follow/angular.js';
/** The commands every framework's hook returns beside the state. */
export type CollaborationCommands<O extends object = CollaborationOptions> = Pick<EditorCollaboration<O>, 'join' | 'leave' | 'reconnect'>;
/**
 * Angular: collaboration of the editor a `viewChild` signal holds, as a `state` signal with the
 * commands. Pass Angular's own functions (`{ signal, effect, untracked, inject, DestroyRef }`) and
 * call it in an injection context.
 */
export declare function injectEditorCollaboration<O extends object = CollaborationOptions>(angular: AngularFollow, target: () => unknown): CollaborationCommands<O> & {
    readonly state: () => EditorCollaborationState;
};
