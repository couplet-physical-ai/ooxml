import type { CollaborationFailure } from './collaboration-failure.js';
import type { ConnectionStatus, SanitizedPresence } from './collaboration-presence.js';
export interface CollaborationShellInput {
    /** Host permission is a ceiling; collaboration never grants it. */
    authorizedCanEdit: boolean;
    configured: boolean;
    /** Includes the active session's role and readiness, not an unvalidated config role. */
    readOnly: boolean;
    /** A real source is loading. A blank document is not a pending source. */
    sourcePending: boolean;
    sourceError: boolean;
    status: ConnectionStatus;
    /** Why the session failed to start (the session controller's `failure`). */
    failure?: CollaborationFailure | null;
    remoteUsers: readonly SanitizedPresence[];
}
export interface CollaborationShellState {
    canEdit: boolean;
    status: ConnectionStatus;
    /** Why the session failed while `status` is `error`; `null` otherwise. */
    failure: CollaborationFailure | null;
    remoteUsers: readonly SanitizedPresence[];
    connectedCount: number;
}
export type CollaborationShellEditInput = Pick<CollaborationShellInput, 'authorizedCanEdit' | 'configured' | 'readOnly' | 'sourcePending' | 'sourceError'>;
export declare function resolveCollaborationShellEditability(input: CollaborationShellEditInput): boolean;
/** Map the existing session state into custom chrome without another sync policy. */
export declare function resolveCollaborationShellState(input: CollaborationShellInput): CollaborationShellState;
export type CollaborationShellTranslate = (key: string, params?: Record<string, string | number>) => string;
/**
 * One-line, localised status for a custom shell's `role="status"` readout.
 *
 * Every binding's custom-shell demo renders this same string under the same
 * `Collaboration status` label, so the framework-neutral e2e helper that
 * waits for the shell to become editable (`waitForHostEditing`) reads every
 * binding the same way. Three of five demos once phrased it differently and
 * the helper silently skipped them; on vanilla, that let a peer double-click
 * before its edit gate opened. An errored session names its reason after the
 * status.
 */
export declare function describeCollaborationShellState(state: Pick<CollaborationShellState, 'canEdit' | 'status' | 'connectedCount'> & Partial<Pick<CollaborationShellState, 'failure'>>, translate: CollaborationShellTranslate): string;
//# sourceMappingURL=collaboration-shell-state.d.ts.map