/**
 * The collaboration session lifecycle every PowerPoint binding adapts.
 *
 * Each binding used to carry its own copy of "join a room": validate the room
 * id, open a provider or same-browser room when the config needs one
 * (`openOwnedCollaboration`), resolve the transport, refuse a ws:// socket
 * from an https page, build the Y.Doc and provider, drive the connection
 * status (immediately connected for WebRTC, a connect timeout for websocket, a
 * drop back to `disconnected` that re-gates writes), keep the typed reason a
 * start failed (`failure`), open the first-write gate on the provider's sync,
 * leave the room on `pagehide`, and tear it all down again. This controller is
 * that lifecycle, once.
 *
 * What stays in the binding is the document and presence mapping: it hears
 * {@link CollaborationSessionControllerDeps.onOpen} with the live session and
 * {@link CollaborationSessionControllerDeps.onClose} before it is disposed.
 * A borrowed host session (`externalSession`) has no transport: the binding's
 * readiness logic reports its status through {@link
 * CollaborationSessionController.setStatus} and opens the gate itself.
 *
 * @module render/controller/collaboration-session-controller
 */
import type { UpdateRefusalCode } from 'ooxml-core/collab';
import type { CollaborationConfig, CollaborationTransport } from '../../types.js';
import type { CollaborationFailure } from '../collaboration-failure.js';
import type { CollaborationInput } from '../collaboration-options.js';
import type { ConnectionStatus } from '../collaboration-presence.js';
import type { SyncGate } from '../collaboration-sync-gate.js';
import type { CollabYjsModules, CollabYSession } from '../collaboration-yjs-session.js';
import type { PptxController } from './controller.js';
/** What the chrome and the document layer read from the session. */
export interface CollaborationSessionState {
    readonly status: ConnectionStatus;
    /** A session is open (its document and presence are live). */
    readonly active: boolean;
    /** The config the session was started with (its identity), while started. */
    readonly config: CollaborationConfig | null;
    /** The effective config once a provider or same-browser room prepared it. */
    readonly prepared: CollaborationConfig | null;
    readonly transport: CollaborationTransport | null;
    /** The local awareness client id, while active. */
    readonly clientId: number | null;
    /** The first-write gate is open (only tracked for the controller's own gate). */
    readonly synced: boolean;
    /** Why the last start failed while `status` is `error`; `null` otherwise. */
    readonly failure: CollaborationFailure | null;
    /**
     * Why sharing stopped, when an update from the room was refused: the status is then `error`
     * until {@link CollaborationSessionController.retry} or a new start.
     */
    readonly refusal: UpdateRefusalCode | null;
}
/** Timer seam; defaults to the global timers. */
export interface CollaborationSessionTimers {
    setTimeout(handler: () => void, ms: number): unknown;
    clearTimeout(id: unknown): void;
}
export interface CollaborationSessionControllerDeps {
    /** The binding's lazy `yjs` / `y-websocket` / `y-webrtc` loaders. */
    modules?: CollabYjsModules;
    /** Open the session; defaults to `openCollaborationYSession` with {@link modules}. */
    openSession?(config: CollaborationConfig, transport: CollaborationTransport): Promise<CollabYSession>;
    /**
     * The binding's own first-write gate. Without one the controller keeps its
     * own (see {@link CollaborationSessionController.gate}) and reports
     * `synced` in its state.
     */
    gate?: SyncGate;
    /** The controller's own gate opened: perform the deferred first write. */
    onSynced?(): void;
    /** A session is starting with `config` (again once a room prepared it). */
    onBegin?(config: CollaborationConfig): void;
    /** The session is live: attach the document and presence mapping. */
    onOpen?(session: CollabYSession, config: CollaborationConfig, transport: CollaborationTransport): void;
    /** The session is ending (also on every restart): detach before it is disposed. */
    onClose?(): void;
    /**
     * An update from the room was refused and sharing stopped (see `refusal` in the state). The
     * binding shows `collaborationRefusalToast` for it.
     */
    onRefused?(code: UpdateRefusalCode): void;
    /** Leave the room on `pagehide` and rejoin from bfcache (default true). */
    registerTeardown?: boolean;
    connectTimeoutMs?: number;
    timers?: CollaborationSessionTimers;
}
export interface CollaborationSessionController extends PptxController<CollaborationSessionState> {
    /** Join (or re-join) a room; any running session is stopped first. */
    start(input: CollaborationInput): Promise<void>;
    /** Leave the room and release everything this controller opened. */
    stop(): void;
    /** Start again with the last input, after an error or a drop. */
    retry(): Promise<void>;
    /** Report the status of a borrowed host session (its readiness owns it). */
    setStatus(status: ConnectionStatus): void;
    /** The live session, while active. */
    getSession(): CollabYSession | null;
    /** The first-write gate in use (the binding's, or the controller's own). */
    readonly gate: SyncGate;
    destroy(): void;
}
/** Build the session lifecycle controller (see the module note). */
export declare function createCollaborationSessionController(deps: CollaborationSessionControllerDeps): CollaborationSessionController;
//# sourceMappingURL=collaboration-session-controller.d.ts.map