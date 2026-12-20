import { type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
/** The detail of `teams-sign-in-submit`. The credential is a secret: do not log or store it. */
export interface SignInSubmit {
    userId: string;
    credential: string;
}
/**
 * The sign-in screen of a server that requires accounts. Properties: `userId` (prefilled, kept
 * across a re-prompt), `notice` (why it is showing again, for example an expired session),
 * `error` (the last attempt failed), `retryAfter` (seconds a rate limit asks the person to wait),
 * `busy` and `checking` (the server is being asked whether a sign-in is needed). Emits
 * `teams-sign-in-submit` `{ userId, credential }`. The password field is cleared after every
 * attempt and never leaves this element except in that event.
 */
export declare class TeamsSignIn extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        userId: {
            type: StringConstructor;
        };
        notice: {
            type: StringConstructor;
        };
        error: {
            type: StringConstructor;
        };
        retryAfter: {
            type: NumberConstructor;
        };
        busy: {
            type: BooleanConstructor;
        };
        checking: {
            type: BooleanConstructor;
        };
        wait: {
            state: boolean;
        };
    };
    userId: string;
    notice: string;
    error: string;
    retryAfter: number;
    busy: boolean;
    checking: boolean;
    /** Seconds left of a rate-limit wait, counted down here. */
    wait: number;
    private timer;
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(changed: PropertyValues<this>): void;
    disconnectedCallback(): void;
    private submit;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsSignIn: import("../../index.js").Definer;
