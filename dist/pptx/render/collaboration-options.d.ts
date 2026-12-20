import type { CollaborationOptions, CollabSession } from 'ooxml-core/collab';
import type { CollaborationConfig } from '../types.js';
import type { ExternalCollaborationSession } from './collaboration-external-session.js';
/**
 * What a host may set as `collaboration`: PowerPoint's own {@link CollaborationConfig}, or the
 * shared `CollaborationOptions` contract Word, Excel and Visio take (`session`, `user`,
 * `intent`, `provider`, `webrtc`). Without a `session`, a `provider`, `webrtc` or a room with neither `serverUrl` nor
 * `transport: 'webrtc'` is opened by the viewer itself (see `openOwnedCollaboration`).
 */
export type CollaborationInput = CollaborationConfig | CollaborationOptions;
/**
 * Whether `config` came from shared-contract input that names no server, transport or provider:
 * a room shared between windows of this browser over a BroadcastChannel. A legacy config with a
 * blank `serverUrl` is not one: that keeps meaning the serverless WebRTC transport.
 */
export declare function isSameBrowserRoom(config: CollaborationConfig): boolean;
/**
 * A host `CollabSession` as the borrowed session the bindings observe. One object per session
 * (the bindings require a stable reference); the snapshot object only changes with its values.
 * Written against the session's public surface so no Yjs runtime is imported here.
 */
export declare function externalSessionFromCollabSession(session: CollabSession<object>): ExternalCollaborationSession;
/**
 * Normalise the `collaboration` a host passed into a {@link CollaborationConfig}. Every binding
 * calls this at the one place it reads the prop. A legacy config returns as is (same object);
 * shared-contract input maps `session` to a stable `externalSession`, `user` to the user fields
 * (explicit legacy fields win) and `intent` to `sessionIntent`. A `provider` is carried on the
 * config; `needsOwnedSession` then tells the binding to open the session when it starts.
 */
export declare function resolveCollaborationConfig(input: CollaborationInput | null | undefined): CollaborationConfig | undefined;
//# sourceMappingURL=collaboration-options.d.ts.map