import { type CollaborationOptions, type CollaborationState, type Collaborator } from 'ooxml-core/collab/light';
import { type FollowController } from '../follow/index.js';
/**
 * Who asked for the room: the host's `collaboration` prop, `join` (of any controller), the editor's
 * own Share dialog (or its `startCollaboration`), or nobody.
 */
export type CollaborationOwner = 'none' | 'prop' | 'join' | 'editor';
export interface EditorCollaborationState extends CollaborationState {
    /** The editor is on the page. */
    mounted: boolean;
    /** `join` was called and the room is not open yet (no editor, no document, or connecting). */
    joining: boolean;
    owner: CollaborationOwner;
    /** Everybody in the room but this window. `people` lists this window first. */
    peers: readonly Collaborator[];
    /** Why the last join failed, or why sharing stopped. Cleared by `join` and `leave`. */
    error: Error | undefined;
}
export interface EditorCollaboration<O extends object = CollaborationOptions> extends FollowController<EditorCollaborationState> {
    /**
     * Shares the document in a room. Before the editor is mounted it waits for it, and a remounted
     * editor joins again. Resolves once the room is open (`synced` follows in the state); rejects
     * when the `collaboration` prop or the Share dialog holds a room, when the room cannot be opened,
     * or when `leave` or the prop replaces it. Failures are in `error` too, so the promise may be
     * ignored. Joining another room from a joined one moves there.
     */
    join(options: O): Promise<EditorCollaborationState>;
    /**
     * Leaves the room `join` or the Share dialog opened and forgets it. Returns false, and changes
     * nothing, when there is none or when the `collaboration` prop holds it: clear the prop instead.
     */
    leave(): boolean;
    /** Restarts the connection, keeping the document and queued changes. False when not shared. */
    reconnect(): boolean;
}
export declare const COLLABORATION_PROP_MESSAGE = "The collaboration prop holds the room. Clear it before joining another.";
/** Creates a controller; point it at an editor with `follow` (a handle, an instance, an element). */
export declare function createEditorCollaboration<O extends object = CollaborationOptions>(): EditorCollaboration<O>;
