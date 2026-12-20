/**
 * collaboration-yjs-session.ts: the live Yjs document, its factories and its
 * transport (or a borrowed host session) for one PowerPoint collaboration
 * session, written once instead of in every binding.
 *
 * `yjs` stays an optional peer of the bindings, so the binding passes its own
 * loader (`loadYjs: () => import('yjs')`): the document and the provider must
 * come from the same Yjs instance.
 *
 * @module render/collaboration-yjs-session
 */
import type { CollaborationConfig, CollaborationTransport } from '../types.js';
import type { AwarenessLike } from './collaboration-presence-publisher.js';
import type { CollabProviderHandle, CollabTransportModules } from './collaboration-provider.js';
import type { YDocLike, YjsFactories } from './collaboration-sync.js';
/** `import('yjs')`, structurally. */
export interface YjsModuleLike {
    Doc: new () => unknown;
    Map: new () => unknown;
    Array: new () => unknown;
    Text: new () => unknown;
    snapshot(doc: never): unknown;
    equalSnapshots(a: never, b: never): boolean;
}
/** The binding's lazy loaders: `yjs` plus the two transports (or its own provider factory). */
export interface CollabYjsModules extends CollabTransportModules {
    loadYjs(): Promise<unknown>;
    /** Build the provider; defaults to `createCollabProvider` with these loaders. */
    createProvider?(transport: CollaborationTransport, config: CollaborationConfig, doc: unknown): Promise<CollabProviderHandle>;
}
/** One session's document, factories and transport. */
export interface CollabYSession {
    doc: YDocLike;
    factories: YjsFactories;
    awareness: AwarenessLike;
    /** The owned transport; absent for a borrowed host session. */
    provider?: CollabProviderHandle;
    /** Destroy what this session owns (never the host's document). */
    dispose(): void;
}
/** The factories the shared reconcile helpers use, bound to one document. */
export declare function createYjsFactories(Y: YjsModuleLike, doc: unknown): YjsFactories;
/**
 * Open the session for `config`: a borrowed host session (`externalSession`,
 * no transport, a presence lease) or a fresh Y.Doc with the requested provider.
 */
export declare function openCollaborationYSession(config: CollaborationConfig, transport: CollaborationTransport, modules: CollabYjsModules): Promise<CollabYSession>;
//# sourceMappingURL=collaboration-yjs-session.d.ts.map