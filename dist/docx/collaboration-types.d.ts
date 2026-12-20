import type { CollaborationOptions, CollaborationState, Collaborator } from 'ooxml-core/collab';
/**
 * How to join a shared document (see `CollaborationOptions`): `session`, `provider`, `serverUrl`,
 * else a BroadcastChannel. The user name defaults to `reviewAuthor`. The room name doubles as the
 * Word `documentId`, so every participant must have loaded the same source package. `intent:
 * 'join'` never seeds an empty room; anything else lets this window seed it.
 */
export type DocxCollaborationOptions = CollaborationOptions;
/** One person in the room, as `collaboration-change` lists them. */
export type DocxCollaborator = Collaborator;
/** Collaboration state, reported by `collaborationState` and the `collaboration-change` event. */
export type DocxCollaborationState = CollaborationState;
export declare const OFF_STATE: DocxCollaborationState;
