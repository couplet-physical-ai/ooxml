import type { UpdateRefusalCode } from 'ooxml-core/collab';
import type { CollaborationConfig } from '../types.js';
/** The default author name when the host sets none. */
export declare const DEFAULT_OWNED_USER_NAME = "PowerPoint user";
/** BroadcastChannel name prefix: one per product so their rooms never cross. */
export declare const POWERPOINT_BROADCAST_PREFIX = "ooxml-pptx:";
/**
 * Whether PowerPoint's own y-websocket / y-webrtc path cannot serve `config`, so the viewer opens
 * a session of its own. The shared contract order is `session` > `provider` > `webrtc` > `serverUrl` >
 * BroadcastChannel: a host session (`externalSession`) is always borrowed, a `provider` always
 * or `webrtc` wins over `serverUrl`, a `serverUrl` (websocket) or `transport: 'webrtc'` stays on the built-in
 * provider path, and shared-contract input with none of those shares between windows of this
 * browser. A legacy config whose `serverUrl` is blank keeps its serverless WebRTC meaning.
 */
export declare function needsOwnedSession(config: CollaborationConfig): boolean;
/** A pending or finished owned session, released exactly once by the binding that started it. */
export interface OwnedCollaboration {
    /**
     * The config with the owned session as its `externalSession`, or `null` when
     * {@link OwnedCollaboration.release} ran first (the session is then already destroyed).
     * Rejects with a {@link CollaborationStartError} naming why no session can be opened.
     */
    readonly ready: Promise<CollaborationConfig | null>;
    /** Destroy the owned session, now or as soon as the lazy runtime import settles. */
    release: () => void;
    /** Hear each update the owned session refused (it has stopped syncing by then). */
    onRefused: (listener: (code: UpdateRefusalCode) => void) => void;
}
/**
 * Open the session `config` asks for through the shared `openCollaborationSession` (a `provider`
 * or, without one, a BroadcastChannel between windows of this browser). `ooxml-core/collab`
 * (and with it the Yjs runtime the bindings already share) is imported only now. The session is
 * presented through the borrowed-session path, so readiness, `sessionIntent: 'join'` and role
 * handling are the ones a host session gets; only the lifetime differs: `release` destroys it.
 */
export declare function openOwnedCollaboration(config: CollaborationConfig): OwnedCollaboration;
//# sourceMappingURL=collaboration-owned-session.d.ts.map