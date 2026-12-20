import type { CollaborationState, CollaborationWriteBackState } from 'ooxml-core/collab';
import { type ConnectionStatus } from './collaboration-presence.js';
export type { CollaborationState };
/** What every binding already tracks about the session it shows. */
export interface CollaborationStateInput {
    /** A session is joined (viewer-owned or host-owned). False yields {@link COLLABORATION_OFF}. */
    active: boolean;
    roomId?: string | undefined;
    status: ConnectionStatus;
    /** The first exchange with the room finished (the first-write gate is open). */
    synced: boolean;
    /** The local awareness client id; the local person is omitted until it is known. */
    clientId?: number | null | undefined;
    userName?: string | undefined;
    userColor?: string | undefined;
    /** Remote presences, as each binding sanitises them for cursors and avatars. */
    remoteUsers: readonly {
        clientId: number;
        userName: string;
        userColor: string;
    }[];
    /** The owner's write-back status; see {@link writeBackReport}. Omitted for everyone else. */
    writeBack?: CollaborationWriteBackState | undefined;
}
/**
 * The write-back status to report: only the window that writes back (role `owner` with an
 * `onWriteBack`) reports one, `idle` until the scheduler has something to say.
 */
export declare function writeBackReport(config: {
    role?: string | undefined;
    onWriteBack?: unknown;
} | null | undefined, state: CollaborationWriteBackState | undefined): CollaborationWriteBackState | undefined;
/** The state of an editor that is not sharing. One frozen object, so `===` tells it apart. */
export declare const COLLABORATION_OFF: CollaborationState;
/** Build the shared `CollaborationState` a host reads from the PowerPoint viewer. */
export declare function buildCollaborationState(input: CollaborationStateInput): CollaborationState;
/** True when two states report the same thing, so a binding only emits real changes. */
export declare function collaborationStatesEqual(a: CollaborationState, b: CollaborationState): boolean;
/**
 * Emits the state to `report` when it differs from the last one reported. Start with
 * {@link COLLABORATION_OFF} as the baseline, so an editor that never shares stays silent.
 */
export declare function createCollaborationStateReporter(report: (state: CollaborationState) => void): {
    update: (state: CollaborationState) => void;
    current: () => CollaborationState;
};
//# sourceMappingURL=collaboration-state.d.ts.map