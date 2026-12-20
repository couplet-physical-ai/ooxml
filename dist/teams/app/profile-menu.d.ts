import { nothing, type PropertyValues } from 'lit';
import { type StatusDuration, type TeamsState } from 'ooxml-core/teams';
import { TeamsLitElement } from '../i18n/lit-element.js';
import { type TeamsI18n } from '../i18n/translator.js';
/** When a status or message ends, as the short sentence under the field ("Until 3:30 PM"). */
export declare function untilLabel(at: number | null, i18n?: TeamsI18n): string;
export declare class TeamsProfileMenu extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        state: {
            attribute: boolean;
        };
        account: {
            type: StringConstructor;
        };
        open: {
            state: boolean;
        };
        draft: {
            state: boolean;
        };
        resetAfter: {
            state: boolean;
        };
        clearAfter: {
            state: boolean;
        };
    };
    state: TeamsState | null;
    /** The signed-in account's user id on a server with accounts; empty otherwise. */
    account: string;
    open: boolean;
    /** The unsaved text of the status message field. */
    draft: string | null;
    /** The chosen reset-after durations, applied with the next status or message. */
    resetAfter: StatusDuration;
    clearAfter: StatusDuration;
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    private toggle;
    private fire;
    private saveMessage;
    private durationOptions;
    private idleLabel;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineTeamsProfileMenu: import("../../index.js").Definer;
