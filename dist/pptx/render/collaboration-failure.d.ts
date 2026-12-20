/**
 * collaboration-failure.ts: why a PowerPoint collaboration session could not
 * start, as one typed reason every binding renders the same way.
 *
 * The session controller catches every start error. The places that know the
 * cause throw a {@link CollaborationStartError} carrying its
 * {@link CollaborationFailure}; anything else is `unknown`. Each reason maps
 * to one translation key ({@link collaborationFailureMessageKey}), so the
 * status pill, the Share dialog and custom shells all say the same thing.
 *
 * @module render/collaboration-failure
 */
import type { TranslationKey } from '../i18n/index.js';
import type { ConnectionStatus } from './collaboration-presence.js';
/** The reasons a session start fails that the code can actually detect. */
export type CollaborationFailure = 
/** The room id is not 1 to 128 letters, digits, hyphens or underscores. */
'invalid-room'
/** A peer-to-peer (webrtc) session has no valid secret from its invitation link. */
 | 'missing-secret'
/** A password-protected peer-to-peer room needs Web Crypto, which an insecure page lacks. */
 | 'insecure-page'
/** `yjs`, `y-webrtc`, `y-websocket` or the collaboration runtime failed to load. */
 | 'module-unavailable'
/** An https page refused an insecure `ws://` server. */
 | 'insecure-server'
/** The websocket server did not connect before the timeout. */
 | 'server-unreachable'
/** A same-browser room was asked for in a browser without BroadcastChannel. */
 | 'no-broadcast'
/** Anything else, including a host provider that threw. */
 | 'unknown';
/** A start error whose cause is known. */
export declare class CollaborationStartError extends Error {
    readonly failure: CollaborationFailure;
    constructor(failure: CollaborationFailure, message: string, options?: {
        cause?: unknown;
    });
}
/** The reason behind a caught start error (`unknown` when nothing classified it). */
export declare function collaborationFailureOf(error: unknown): CollaborationFailure;
/**
 * The translation key that explains an errored session, or `null` while the
 * status is not `error`. A borrowed host session that errors carries no
 * reason; it gets the transport-neutral `unknown` text.
 */
export declare function collaborationFailureMessageKey(status: ConnectionStatus, failure: CollaborationFailure | null): TranslationKey | null;
/** Run a lazy module loader, classifying a rejected import as `module-unavailable`. */
export declare function loadCollaborationModule<T>(name: string, load: () => Promise<T>): Promise<T>;
/**
 * Throw `insecure-page` when Web Crypto is missing. y-webrtc derives the room
 * key from its password with `crypto.subtle`, which only secure pages (https or
 * localhost) have; without it the provider constructor throws a bare TypeError.
 */
export declare function requirePeerToPeerCrypto(subtle?: unknown): void;
//# sourceMappingURL=collaboration-failure.d.ts.map