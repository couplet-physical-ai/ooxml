/**
 * Host-managed hand-off for the presenter and audience windows (issue #897).
 *
 * By default the presenter stores the deck in the page's IndexedDB, keeps the audience window in
 * step over a `BroadcastChannel` and opens the audience on its own address. A viewer in an
 * opaque-origin frame (`<iframe sandbox="allow-scripts allow-popups">` without
 * `allow-same-origin`) has neither, so the host supplies them: `storeDeck` and `loadDeck` carry
 * the bytes, `channel` (or `createChannel`) carries the snapshots and `audienceUrl` names the
 * page the audience window opens. Every binding takes the same {@link PptxPresenterSessionOptions}
 * and maps it onto the shared controller with {@link presenterSessionHostDeps}; the audience
 * side reads the deck with {@link loadPresenterSessionDeck}.
 *
 * @module render/controller/presenter-session-host
 */
import type { PresenterSessionChannel, PresenterSessionControllerDeps } from './presenter-session-controller.js';
type DeckBytes = ArrayBuffer | Uint8Array;
/** What a host's `storeDeck` hook is told besides the session and the bytes. */
export interface PresenterSessionDeckContext {
    /**
     * The audience window `window.open()` returned, still blank: the deck is stored before it
     * navigates, so a message posted to it now is lost. Answer the audience page's request
     * once it has loaded instead (its `event.source`, or keep this reference).
     */
    readonly audienceWindow: Window;
}
/** Why the audience window could not be given the deck. */
export type PresenterSessionHandoffStage = 'route' | 'source' | 'store';
/**
 * The audience window could not be opened with the deck: the route was refused (`route`), the
 * deck could not be serialised (`source`) or stored (`store`; for example an opaque-origin
 * sandboxed frame, which has no IndexedDB, with no host `storeDeck` hook). `cause` is the
 * original error.
 */
export declare class PresenterSessionHandoffError extends Error {
    readonly stage: PresenterSessionHandoffStage;
    constructor(stage: PresenterSessionHandoffStage, cause: unknown);
}
/**
 * The host's own transport for the presenter and audience windows. Pass the same option to the
 * presenter's viewer and to the audience page's viewer. Any hook left out keeps its default:
 * IndexedDB for the deck, `BroadcastChannel` for the snapshots, this page's address for the
 * audience window.
 */
export interface PptxPresenterSessionOptions {
    /**
     * Presenter: the HTTP(S) page the audience window opens, instead of this page's address.
     * The viewer appends its `#pptx-audience&nonce=<sessionId>` fragment.
     */
    audienceUrl?(sessionId: string): string | URL;
    /** Presenter: hand the deck to the audience session, instead of the IndexedDB store. */
    storeDeck?(sessionId: string, bytes: DeckBytes, context: PresenterSessionDeckContext): Promise<void> | void;
    /** Audience: read the deck the presenter handed over, when the viewer was given no source. */
    loadDeck?(sessionId: string): Promise<DeckBytes | null | undefined> | DeckBytes | null | undefined;
    /** Drop the host's copy of the deck when the session ends. Make it idempotent. */
    clearDeck?(sessionId: string): Promise<void> | void;
    /**
     * The snapshot transport, instead of a `BroadcastChannel`. The host owns it: the viewer
     * subscribes and unsubscribes but never closes it.
     */
    channel?: PresenterSessionChannel;
    /** Open a snapshot transport per session, which the viewer closes. `channel` wins when both are set. */
    createChannel?(): PresenterSessionChannel | null;
}
/** The default snapshot transport: a `BroadcastChannel`, or null where there is none. */
export declare function createDefaultPresenterChannel(): PresenterSessionChannel | null;
/**
 * The controller deps for a binding's `presenterSession` option: the hooks the host set, and
 * nothing for the ones it left out, so the defaults stay in force.
 */
export declare function presenterSessionHostDeps(options: PptxPresenterSessionOptions | null | undefined): Pick<PresenterSessionControllerDeps, 'audienceUrl' | 'createChannel' | 'storeDeck' | 'clearDeck'>;
/**
 * Like {@link presenterSessionHostDeps}, for a binding that only knows the option after the
 * controller exists (an Angular service created before its component's inputs are set): each
 * hook reads the option when it runs and falls back to the default when the host left it out.
 */
export declare function deferredPresenterSessionHostDeps(read: () => PptxPresenterSessionOptions | null | undefined): Required<Pick<PresenterSessionControllerDeps, 'audienceUrl' | 'createChannel' | 'storeDeck' | 'clearDeck'>>;
/**
 * Audience: the deck the presenter handed to `sessionId`, through the host's `loadDeck` or the
 * IndexedDB default. Null when there is none.
 */
export declare function loadPresenterSessionDeck(options: PptxPresenterSessionOptions | null | undefined, sessionId: string): Promise<Uint8Array | null>;
/**
 * The audience session a framework binding should load through the host's `loadDeck`, or null.
 * Only when this page is an audience window (`hash`), the host set `loadDeck` and gave the viewer
 * no deck of its own: without the hook the host keeps loading the audience deck itself, as before
 * (`loadAudienceContent`), and a deck the host passes always wins.
 */
export declare function hostAudienceDeckSession(options: PptxPresenterSessionOptions | null | undefined, hasSource: boolean, hash?: string): string | null;
/** The page the audience window opens: the host's HTTP(S) route, or this page. */
export declare function audienceRoute(pageHref: string, target: string | URL | undefined): string;
export {};
//# sourceMappingURL=presenter-session-host.d.ts.map