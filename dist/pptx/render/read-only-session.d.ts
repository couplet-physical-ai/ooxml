/**
 * Shared session model for the read-only banner (`pptx-ui-read-only-banner`).
 *
 * `readOnlyRecommendation` says whether a loaded deck asks to be opened read-only. What the user
 * does about it during the session (hide the banner, lift the lock with Edit anyway or the right
 * password, open and cancel the password prompt) is the same in every binding, so it lives here.
 * The session is a plain value each host keeps in its own reactive container:
 * {@link reduceReadOnlySession} is the only place it changes, {@link readOnlyLocked} and
 * {@link readOnlyBannerVisible} derive the edit gate and the banner from it,
 * {@link readOnlyBannerState} builds the element's state, {@link readOnlySessionActions} binds the
 * banner's actions (Unlock through {@link runReadOnlyPasswordCheck}) to the host's store and
 * {@link dispatchReadOnlyBannerIntent} routes the element's requests.
 *
 * DOM-free and framework-free.
 */
import type { PptxModifyVerifier } from 'ooxml-core/pptx';
import type { ChromeTranslate, ReadOnlyBannerPasswordError, ReadOnlyBannerViewState } from './chrome-controls-state.js';
import type { ModifyPasswordCheckResult } from './modify-password-check.js';
import type { ReadOnlyRecommendation } from './read-only-recommendation.js';
/** What the user has done about the current deck's read-only recommendation. */
export interface ReadOnlySession {
    /** The banner is closed: Dismiss, Edit anyway or the right password. */
    readonly bannerHidden: boolean;
    /** Edit anyway (or the right password) lifted the lock. Dismiss never does. */
    readonly editAnyway: boolean;
    /** The inline password form replaces Edit anyway and Dismiss. */
    readonly passwordPromptOpen: boolean;
    /** Why the last check failed; null before one and after Cancel, a reopen or success. */
    readonly passwordError: ReadOnlyBannerPasswordError | null;
    /** A submitted password is being checked. */
    readonly checkingPassword: boolean;
    /**
     * Which check a result belongs to. A new load, Cancel and every new check move it on, so a
     * check that finishes after one of them is dropped instead of unlocking the wrong deck.
     */
    readonly passwordCheck: number;
}
/** A session before the user has done anything. */
export declare const INITIAL_READ_ONLY_SESSION: ReadOnlySession;
export type ReadOnlySessionEvent = 
/** A new deck: everything starts over and a check still running is dropped. */
{
    readonly type: 'reset';
}
/** Edit anyway: the password prompt when the deck requires one, otherwise unlock. */
 | {
    readonly type: 'editAnyway';
    readonly requiresPassword: boolean;
}
/** Dismiss: hide the banner, keep the lock. */
 | {
    readonly type: 'dismiss';
}
/** The prompt's Cancel: close it, forget the error, drop a check still running. */
 | {
    readonly type: 'cancelPassword';
}
/** Unlock: start a check. Ignored while one is already running. */
 | {
    readonly type: 'checkStarted';
}
/** A check finished; applied only while it is still the current one. */
 | {
    readonly type: 'checkFinished';
    readonly check: number;
    readonly result: ModifyPasswordCheckResult;
};
/** The one transition function. Returns `session` itself when the event changes nothing. */
export declare function reduceReadOnlySession(session: ReadOnlySession, event: ReadOnlySessionEvent): ReadOnlySession;
/** The recommendation fields the derived flags read; null or undefined means none. */
export type ReadOnlySessionRecommendation = Pick<ReadOnlyRecommendation, 'kind' | 'defaultReadOnly'> | null | undefined;
/** Whether editing is locked: the deck recommends read-only and nothing lifted it. */
export declare function readOnlyLocked(recommendation: ReadOnlySessionRecommendation, session: Pick<ReadOnlySession, 'editAnyway'>): boolean;
/** Whether the banner shows: the deck recommends read-only and the banner is still open. */
export declare function readOnlyBannerVisible(recommendation: ReadOnlySessionRecommendation, session: Pick<ReadOnlySession, 'bannerHidden'>): boolean;
/** The banner element's state for a recommendation and the session's prompt. */
export declare function readOnlyBannerState(recommendation: Pick<ReadOnlyRecommendation, 'kind' | 'messageKey'>, session: Pick<ReadOnlySession, 'passwordPromptOpen' | 'passwordError' | 'checkingPassword'>, translate?: ChromeTranslate): ReadOnlyBannerViewState;
/** Where a host keeps its session. `get` must return what the last `set` stored. */
export interface ReadOnlySessionStore {
    get(): ReadOnlySession;
    set(next: ReadOnlySession): void;
}
/** Apply one event to a store; a no-op event leaves the store untouched. */
export declare function applyReadOnlySessionEvent(store: ReadOnlySessionStore, event: ReadOnlySessionEvent): void;
export type ModifyPasswordCheck = (verifier: PptxModifyVerifier | undefined, password: string) => Promise<ModifyPasswordCheckResult>;
/**
 * Unlock: check `password` against the deck's verifier through the transitions. A second submit
 * while a check runs does nothing, and a result that arrives after a new load or Cancel is
 * dropped. `check` defaults to `checkModifyPassword`; a check that throws counts as one this
 * viewer cannot run.
 */
export declare function runReadOnlyPasswordCheck(store: ReadOnlySessionStore, verifier: PptxModifyVerifier | undefined, password: string, check?: ModifyPasswordCheck): Promise<void>;
/** What the actions read from the host when they run. */
export interface ReadOnlySessionSource {
    /** The loaded deck's recommendation; its `requiresPassword` decides what Edit anyway does. */
    recommendation(): Pick<ReadOnlyRecommendation, 'requiresPassword'> | null | undefined;
    /** The loaded deck's `p:modifyVerifier`, which Unlock checks. */
    modifyVerifier(): PptxModifyVerifier | undefined;
}
/** A host's banner actions; also usable as {@link ReadOnlyBannerIntentHandlers}. */
export interface ReadOnlySessionActions {
    /** A new deck loaded. */
    reset(): void;
    editAnyway(): void;
    dismiss(): void;
    cancelPassword(): void;
    submitPassword(password: string): Promise<void>;
}
/** The banner's actions over a host's store, each one a transition. */
export declare function readOnlySessionActions(store: ReadOnlySessionStore, source: ReadOnlySessionSource): ReadOnlySessionActions;
/** A host's handler per banner request; a request without one does nothing. */
export interface ReadOnlyBannerIntentHandlers {
    editAnyway?: (() => void) | undefined;
    dismiss?: (() => void) | undefined;
    cancelPassword?: (() => void) | undefined;
    submitPassword?: ((password: string) => void) | undefined;
}
/** Route the banner's `read-only-request` event to the host's handler for it. */
export declare function dispatchReadOnlyBannerIntent(event: Event, handlers: ReadOnlyBannerIntentHandlers): void;
//# sourceMappingURL=read-only-session.d.ts.map