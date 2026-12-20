import type { TeamsClient, TeamsState } from 'ooxml-core/teams';
import { type HandleSpec, type StateSpec, type StateStore } from '../../bindings/index.js';
import type { OpenFileDetail, TeamsApp } from './teams-app.js';
/**
 * Anything that holds Teams state: a core `TeamsClient`, the handle of a mounted binding or the
 * `<teams-app>` element (through `teamsStateSource`). The state hooks of every binding read one.
 */
export interface TeamsStateSource {
    getState(): TeamsState | null;
    /** Calls `listener` after every change; returns the unsubscribe. */
    subscribe(listener: () => void): () => void;
}
/**
 * The imperative handle of every Teams binding (React `ref`, Vue template ref, Angular component,
 * Solid `ref` callback, Svelte `bind:this`, `mountTeams`). It is a `TeamsStateSource` for the
 * mounted element, so the state hooks follow the UI on screen, across client restarts.
 */
export interface TeamsHandle extends TeamsStateSource {
    /** The `<teams-app>` element. */
    readonly element: TeamsApp;
    /** The live core client, or `null` before mount, while signed out or disconnected. */
    readonly client: TeamsClient | null;
    /** Starts the client again (after `disconnect()`, or to reconnect now). */
    connect(): void;
    /** Stops the client until `connect()`. Nothing before mount. */
    disconnect(): void;
    /** Opens a channel or chat as if it was clicked; `false` when an unsaved preview kept it. */
    selectChannel(channelId: string): boolean;
    /** Posts a message to the selected channel or chat (the composer's draft is not touched). */
    send(input: Parameters<TeamsClient['send']>[0]): Promise<void>;
    /** Opens the call of a channel or chat (default the selected one) at its pre-join screen. */
    startCall(channelId?: string): void;
    /** Leaves the call. Nothing before mount. */
    leaveCall(): void;
    /** Shows a website or file in the content preview without posting it. */
    previewContent(detail: OpenFileDetail): void;
    /** Moves the keyboard to the message box (or the app bar). Nothing before mount. */
    focus(): void;
}
/** The handle members and how each behaves before mount (see `deferredHandle`). */
export declare const TEAMS_HANDLE: HandleSpec<TeamsHandle>;
/** The `DeferredHandleOptions` of every Teams binding. */
export declare const TEAMS_HANDLE_OPTIONS: {
    readonly message: "Teams is not mounted";
};
/** The handle members for one element: what a binding exposes once it has mounted. */
export declare function teamsHandle(el: TeamsApp): TeamsHandle;
/**
 * The element's state for the shared binding kit: the snapshot `<teams-app>` shows, following
 * every client it starts (`subscribeState`). Snapshots are immutable, so identity is equality.
 */
export declare const TEAMS_STATE: StateSpec<TeamsApp, TeamsState | null>;
/**
 * The state store behind every Teams state hook: the shared store a binding's handle carries
 * (`stateOf`), or, for a client or another source, its own `subscribe` and `getState`.
 */
export declare function teamsStateStore(source: TeamsStateSource | null | undefined): StateStore<TeamsState | null>;
/** The state of a client, a handle or a `<teams-app>` element, as one source. */
export declare function teamsStateSource(source: TeamsStateSource | TeamsApp): TeamsStateSource;
