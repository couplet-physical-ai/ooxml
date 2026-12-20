import { type UpdateRefusedError } from 'ooxml-core/collab/light';
import type { CollaborationConfig, CollaborationTransport } from '../types.js';
import type { AwarenessLike } from './collaboration-presence-publisher.js';
/** A transport-agnostic view of a live Yjs provider. */
export interface CollabProviderHandle {
    /** The provider's awareness instance. */
    awareness: AwarenessLike;
    /**
     * Subscribe to connection-status changes. The callback receives whether the
     * transport currently reports a connection.
     */
    onStatus: (cb: (connected: boolean) => void) => void;
    /** Whether the transport reports a connection immediately after creation. */
    connectedNow: boolean;
    /**
     * Subscribe to the provider's initial-document-sync confirmation. Websocket
     * fires reliably once the server sync completes; webrtc only fires when a
     * peer syncs with us (a lone fresh-room peer never receives one, so callers
     * pair this with a grace timer, see `createSyncGate`).
     */
    onSynced: (cb: () => void) => void;
    /** Whether the provider already reports its initial sync as complete. */
    syncedNow: boolean;
    /**
     * Subscribe to refused updates. The provider has dropped the update and stopped syncing
     * when the callback runs (websocket only: y-webrtc applies peer messages with no hook).
     */
    onRefused?: (cb: (error: UpdateRefusedError) => void) => void;
    /** Tear the provider down (departure, awareness withdrawal, disconnect, destroy). */
    destroy: () => void;
}
/** The provider surface shared by `y-websocket` and `y-webrtc`. */
interface YProviderLike {
    awareness: unknown;
    on(event: string, cb: (payload: never) => void): void;
    destroy(): void;
}
interface YWebsocketProviderLike extends YProviderLike {
    wsconnected: boolean;
    synced: boolean;
    disconnect(): void;
}
/** `import('y-websocket')`, structurally. */
export interface YWebsocketModuleLike {
    WebsocketProvider: new (serverUrl: string, roomId: string, doc: never, opts?: {
        params?: Record<string, string>;
    }) => YWebsocketProviderLike;
}
/** `import('y-webrtc')`, structurally. */
export interface YWebrtcModuleLike {
    WebrtcProvider: new (roomId: string, doc: never, opts?: {
        signaling?: string[];
        password?: string;
    }) => YProviderLike;
}
/** The binding's lazy loaders for the optional transport packages. */
export interface CollabTransportModules {
    loadWebsocket(): Promise<unknown>;
    loadWebrtc(): Promise<unknown>;
}
/**
 * Create and return a normalised provider handle for the requested transport.
 * Callers must destroy any previous provider first: y-webrtc throws when the
 * same room is joined twice within one page.
 */
export declare function createCollabProvider(transport: CollaborationTransport, config: CollaborationConfig, doc: unknown, modules: CollabTransportModules): Promise<CollabProviderHandle>;
export {};
//# sourceMappingURL=collaboration-provider.d.ts.map