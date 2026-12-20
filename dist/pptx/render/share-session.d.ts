/**
 * Framework-neutral Share dialog form, invitation-link, and join parsing.
 * Every UI binding emits the same CollaborationConfig shape from these helpers.
 */
import { type ShareLinkParam } from 'ooxml-core/collab/light';
import type { TranslationKey } from '../i18n/index.js';
import type { CollaborationConfig } from '../types.js';
/** A fresh peer-to-peer session secret (`createShareSecret` in `ooxml-core/collab`). */
export { createShareSecret } from 'ooxml-core/collab/light';
export interface ShareSessionDefaults {
    roomId?: string;
    userName?: string;
    serverUrl?: string;
}
export interface ShareSessionFields {
    roomId: string;
    userName: string;
    serverUrl: string;
}
export interface JoinSessionFields {
    /** A complete invitation URL or a room ID. */
    invitation: string;
    userName: string;
    /** Used when `invitation` is a room ID rather than a complete URL. */
    serverUrl: string;
}
export declare function seedShareSessionFields(defaults?: ShareSessionDefaults): ShareSessionFields;
export declare function canCreateCollaborationSession(fields: ShareSessionFields): boolean;
export declare function buildCreateCollaborationConfig(fields: ShareSessionFields): CollaborationConfig | null;
/**
 * Parse an invitation produced by any framework binding (or any product: the links are the
 * shared `ooxml-core/collab` format). Complete links carry the standard `room`, `server`,
 * `transport`, and optional `signaling` query parameters, and a peer-to-peer link its secret in
 * the `#key=` fragment (without one it names no session). A bare room ID uses the supplied
 * fallback server, and names no session without one.
 */
export declare function buildJoinCollaborationConfig(fields: JoinSessionFields): CollaborationConfig | null;
export declare function canJoinCollaborationSession(fields: JoinSessionFields): boolean;
/**
 * The reason the Share dialog's form shows above its fields: on the join tab, why the typed
 * invitation cannot join (a peer-to-peer link without its `#key=` secret); otherwise
 * `sessionFailureKey`, why the last session failed to start.
 */
export declare function shareFormFailureKey<K extends string>(form: {
    mode: 'create' | 'join';
    invitation: string;
}, sessionFailureKey: K | null): TranslationKey | K | null;
/**
 * The invitation link for `config` (under `param`, `room` or a broadcast's `broadcast`). A session
 * without a server is peer-to-peer in PowerPoint, so its link says so and carries the secret in
 * its fragment; without a secret there is no session to join, so only the room code is returned.
 */
export declare function buildCollaborationShareUrl(config: Pick<CollaborationConfig, 'roomId' | 'serverUrl' | 'transport' | 'signaling' | 'secret'>, location?: {
    origin: string;
    pathname: string;
}, param?: ShareLinkParam): string;
/**
 * The shareable viewer follow-link for a broadcast: its invitation link under the `broadcast`
 * parameter. Returns just the room id when no `origin`/`pathname` are available (non-browser
 * environments) or a peer-to-peer broadcast has no secret.
 */
export declare function buildBroadcastViewerUrl(config: Pick<CollaborationConfig, 'roomId' | 'serverUrl' | 'transport' | 'signaling' | 'secret'>, location?: {
    origin: string;
    pathname: string;
}): string;
//# sourceMappingURL=share-session.d.ts.map