import { type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import type { ChannelTab, TeamsClient } from 'ooxml-core/teams';
import type { FileEmbeds } from './content-preview.js';
import type { OpenFileDetail } from './teams-app.js';
/** Resolves shared tab references to local, short-lived preview URLs. */
export declare class TeamsChannelTab extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        tab: {
            attribute: boolean;
        };
        client: {
            attribute: boolean;
        };
        embeds: {
            attribute: boolean;
        };
        canSave: {
            type: BooleanConstructor;
        };
        detail: {
            state: boolean;
        };
        error: {
            state: boolean;
        };
        hostOpened: {
            state: boolean;
        };
    };
    tab: ChannelTab | null;
    client: TeamsClient | null;
    embeds: FileEmbeds;
    canSave: boolean;
    detail: OpenFileDetail | null;
    error: string;
    hostOpened: boolean;
    private key;
    private owner;
    private generation;
    constructor();
    protected updated(changed: PropertyValues<this>): void;
    disconnectedCallback(): void;
    connectedCallback(): void;
    private resolve;
    private saveCopy;
    private openInHost;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsChannelTab: import("../../index.js").Definer;
