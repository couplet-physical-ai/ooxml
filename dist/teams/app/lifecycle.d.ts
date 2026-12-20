import type { TeamsClient, TeamsState } from 'ooxml-core/teams';
/** `teams-client-change`: a client started (workspace, user or server changed) or stopped. */
export interface TeamsClientChangeDetail {
    client: TeamsClient | null;
}
/** `teams-status-change`: the connection status of the live client. */
export interface TeamsStatusDetail {
    status: TeamsState['status'];
    mode: TeamsState['mode'] | null;
}
/**
 * `teams-error`: `start` when a client could not be created from the settings, `connection` when
 * the live client's connection failed (it keeps retrying; the status says when it is back).
 */
export interface TeamsErrorDetail {
    kind: 'start' | 'connection';
    error: Error;
}
export interface TeamsLifecycleEvents {
    'teams-client-change': TeamsClientChangeDetail;
    'teams-status-change': TeamsStatusDetail;
    'teams-error': TeamsErrorDetail;
}
type Emit = <K extends keyof TeamsLifecycleEvents>(name: K, detail: TeamsLifecycleEvents[K]) => void;
/**
 * A state listener that turns client and status changes into lifecycle events. Register it with
 * the controller's `subscribe`; it compares with what it last saw, so repeated calls are cheap.
 */
export declare function lifecycleListener(read: () => {
    client: TeamsClient | null;
    state: TeamsState | null;
}, emit: Emit): () => void;
export {};
