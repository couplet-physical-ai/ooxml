import type { PersonView, TeamsState } from 'ooxml-core/teams';
export interface TeamsCollaborationState {
    /** The workspace is open (a client runs); false before mount, signed out or disconnected. */
    active: boolean;
    status: TeamsState['status'] | 'off';
    /** `local`: windows of this browser only. */
    mode: TeamsState['mode'] | undefined;
    people: readonly PersonView[];
    /** Everybody online but this window. */
    peers: readonly PersonView[];
    role: 'moderator' | 'member' | undefined;
    /** A newer app wrote the workspace, so this one reads it only. */
    readOnly: boolean;
}
/** Presence and connection of a Teams state snapshot (`useTeamsState`, `handle.getState()`). */
export declare function teamsCollaboration(state: TeamsState | null | undefined): TeamsCollaborationState;
