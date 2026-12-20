/**
 * The presenter and audience windows of a slide show as a headless controller: opening the
 * audience window, handing it the deck, keeping it in step over the `BroadcastChannel`, the
 * Swap Displays command and ending the session, plus the audience side of the same protocol.
 *
 * A page opened with the `#pptx-audience&nonce=...` hash is the audience; any other page is a
 * presenter. The controller owns the {@link PresentationSnapshot} both sides share: a presenter
 * publishes it on every change while an audience window is open, an audience adopts each one it
 * receives.
 *
 * One behaviour where the bindings had drifted:
 *
 *  - the popup opens synchronously inside the user gesture, then the deck is stored and the
 *    popup navigated; with no deck to hand over it is navigated anyway (the host may load its
 *    own source there), and a failed hand-over closes it and is reported through
 *    `onHandoffError` (a {@link PresenterSessionHandoffError}), never silently;
 *  - "audience ready" is answered with the current snapshot, never one captured at open;
 *  - a popup the user closes is noticed within a second and the session ended;
 *  - the stored deck is cleared on close, on page unload and when the audience receives the
 *    exit message.
 *
 * @module render/controller/presenter-session-controller
 */
import type { PresentationSnapshot } from '../presentation-session-types.js';
import type { PptxController } from './controller.js';
import { PresenterSessionHandoffError } from './presenter-session-host.js';
import type { PresenterSessionDeckContext } from './presenter-session-host.js';
export type PresenterSessionRole = 'presenter' | 'audience';
export interface PresenterSessionState {
    readonly role: PresenterSessionRole;
    /** A presenter's audience window is open. Always false for an audience. */
    readonly audienceOpen: boolean;
    /** The open session's id, or '' when none. */
    readonly sessionId: string;
    /** The state both windows share. */
    readonly snapshot: PresentationSnapshot;
}
/** The part of `BroadcastChannel` the controller uses. */
export interface PresenterSessionChannel {
    postMessage(message: unknown): void;
    addEventListener(type: 'message', listener: (event: MessageEvent) => void): void;
    removeEventListener(type: 'message', listener: (event: MessageEvent) => void): void;
    close(): void;
}
type DeckBytes = ArrayBuffer | Uint8Array;
export interface PresenterSessionControllerDeps {
    /** The page's window; defaults to the global `window` (none during SSR). */
    window?: Window | null;
    /** The deck to hand the audience window, or null when there is none. May be async. */
    getSource?(): DeckBytes | null | undefined | Promise<DeckBytes | null | undefined>;
    /** Audience: the presenter's snapshot arrived (after the state was adopted). */
    onAudienceSnapshot?(snapshot: PresentationSnapshot): void;
    /** Audience: the presenter moved to a slide (a snapshot or a bare slide change). */
    onAudienceSlide?(slideIndex: number): void;
    /** Audience: the presenter ended the session. The host decides what that looks like. */
    onAudienceExit?(): void;
    /** Presenter: the audience window was closed, by the user or by {@link PresenterSessionController.closeAudience}. */
    onAudienceClosed?(): void;
    /** The first snapshot's slide; defaults to 0. */
    initialSlideIndex?: number;
    /**
     * An HTTP(S) route owned by the host. The controller appends the audience session fragment;
     * undefined keeps this page's address.
     */
    audienceUrl?(sessionId: string): string | URL | undefined;
    /** The snapshot transport; defaults to a `BroadcastChannel`. */
    createChannel?(): PresenterSessionChannel | null;
    /** Hand the deck to the audience session; defaults to the same-origin IndexedDB store. */
    storeDeck?(sessionId: string, bytes: DeckBytes, context: PresenterSessionDeckContext): Promise<void> | void;
    /** Drop a stored deck; defaults to the same-origin IndexedDB store. */
    clearDeck?(sessionId: string): Promise<void> | void;
    /**
     * Presenter: the deck could not be handed to the audience window, which was closed. Without
     * this hook the error is written to the console.
     */
    onHandoffError?(error: PresenterSessionHandoffError): void;
    /** How often a presenter checks that the popup is still open; defaults to 1000 ms. */
    pollMs?: number;
}
export interface PresenterSessionController extends PptxController<PresenterSessionState> {
    /** Start listening (idempotent); an audience announces itself to its presenter. */
    connect(): void;
    /** Presenter: open the audience window. False when the popup was blocked. */
    openAudience(): boolean;
    /** Presenter: tell the audience the session ended and close its window. */
    closeAudience(): void;
    /** Merge `patch` into the shared snapshot and publish it. */
    updateSnapshot(patch: Partial<PresentationSnapshot>): void;
    /** Replace the shared snapshot (a binding that owns the snapshot elsewhere) and publish it. */
    setSnapshot(snapshot: PresentationSnapshot): void;
    /** Presenter: PowerPoint's Swap Displays. False when no audience window or no Window Management API. */
    swapDisplays(): Promise<boolean>;
    /** The open audience window, for hosts that position or focus it. */
    audienceWindow(): Window | null;
    /** Close the audience window (presenter) and the channel. */
    dispose(): void;
}
/** Create the presenter-session controller for this page. */
export declare function createPresenterSessionController(deps?: PresenterSessionControllerDeps): PresenterSessionController;
export {};
//# sourceMappingURL=presenter-session-controller.d.ts.map