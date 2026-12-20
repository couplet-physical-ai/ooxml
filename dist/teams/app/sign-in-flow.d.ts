import { type TeamsServerConfig, type TeamsSession } from 'ooxml-core/teams';
import { type TeamsI18n } from '../i18n/translator.js';
export type AuthPhase = 'open' | 'checking' | 'required';
export interface SignInHost {
    /** The sign-in state changed: re-render and, if the client must (re)start, do it. */
    changed(): void;
    /** Tell the embedding page (`teams-signed-in`, `teams-signed-out`). */
    emit(name: string, detail: unknown): void;
    /** The display language of the notices and errors the flow words; English when omitted. */
    i18n?(): TeamsI18n;
}
export declare class SignInFlow {
    private readonly host;
    phase: AuthPhase;
    session: TeamsSession | null;
    /** Kept across a re-prompt so the person only retypes the password. */
    userId: string;
    notice: string;
    error: string;
    busy: boolean;
    retryAfterSec: number;
    private readonly accounts;
    private probing;
    private expiryTimer;
    private checkTimer;
    private checking;
    private generation;
    constructor(host: SignInHost);
    private i18n;
    private key;
    /**
     * Whether the client must wait: true while the server is being asked and while the sign-in
     * screen is showing. Call it from every (re)start with the settings-derived config.
     */
    gate(config: TeamsServerConfig): boolean;
    /** The config to start the client with: the session, when there is one, rides along. */
    apply(config: TeamsServerConfig): TeamsServerConfig;
    submit(config: TeamsServerConfig, userId: string, credential: string): Promise<void>;
    /** The session no longer works: back to the sign-in screen, keeping the user id. */
    expire(message: string): void;
    signOut(config: TeamsServerConfig): Promise<void>;
    /** Feed the connection status after every render; a session that stays unusable is checked. */
    watchConnection(connected: boolean, config: TeamsServerConfig): void;
    private scheduleCheck;
    private armExpiry;
    private drop;
    /** Forget everything (the element is leaving the page). */
    dispose(): void;
}
