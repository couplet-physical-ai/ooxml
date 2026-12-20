import type { ReactiveController, ReactiveControllerHost } from 'lit';
import { type ActivityItem, type TeamsClient, type TeamsClientOptions, type TeamsState } from 'ooxml-core/teams';
import type { TeamsI18n } from '../i18n/translator.js';
/**
 * `state` with the workspace's starting channel in the display language while its name and topic
 * are still the ones it was created with (they are stored in English for every peer).
 */
export declare function localizeDefaultChannel(state: TeamsState, i18n: TeamsI18n): TeamsState;
export declare class TeamsController implements ReactiveController {
    private readonly host;
    private readonly onNotice;
    private readonly onNotification;
    private readonly i18n?;
    client: TeamsClient | null;
    private raw;
    private shown;
    private off;
    /** Hosts and bindings that follow the state across client restarts (`subscribe`). */
    private readonly listeners;
    private readonly flush;
    constructor(host: ReactiveControllerHost, onNotice: (text: string) => void, onNotification?: (item: ActivityItem) => void, i18n?: (() => TeamsI18n) | undefined);
    /** The client's state as the host shows it (see `localizeDefaultChannel`). */
    get state(): TeamsState | null;
    /**
     * Calls `listener` after every state change, and when a client starts or stops, for as long as
     * the host lives: one subscription follows every client the host creates. Returns the unsubscribe.
     */
    subscribe(listener: () => void): () => void;
    private changed;
    start(options: TeamsClientOptions): void;
    stop(): void;
    /** Destroys the client; says whether there was one. */
    private teardown;
    hostDisconnected(): void;
    hostConnected(): void;
}
