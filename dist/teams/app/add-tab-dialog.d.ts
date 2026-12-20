import { type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import { type ChannelTab, type FileEntry, type TabContent, type TeamsClient } from 'ooxml-core/teams';
declare const APPS: readonly [{
    readonly id: 'docx';
    readonly label: 'app.word';
    readonly kind: 'docx';
    readonly letter: 'W';
}, {
    readonly id: 'xlsx';
    readonly label: 'app.excel';
    readonly kind: 'xlsx';
    readonly letter: 'X';
}, {
    readonly id: 'pptx';
    readonly label: 'app.powerpoint';
    readonly kind: 'pptx';
    readonly letter: 'P';
}, {
    readonly id: 'vsdx';
    readonly label: 'app.visio';
    readonly kind: 'vsdx';
    readonly letter: 'V';
}, {
    readonly id: 'markdown';
    readonly label: 'app.markdown';
    readonly kind: 'markdown';
    readonly letter: 'M';
}, {
    readonly id: 'site';
    readonly label: 'app.site';
    readonly kind: 'website';
    readonly letter: 'H';
}, {
    readonly id: 'text';
    readonly label: 'app.text';
    readonly kind: 'text';
    readonly letter: 'T';
}, {
    readonly id: 'website';
    readonly label: 'app.website';
    readonly kind: null;
    readonly letter: '↗';
}];
type AppId = (typeof APPS)[number]['id'];
type AddTab = (name: string, content: TabContent, channelId: string, client: TeamsClient, postToChannel: boolean) => ChannelTab | 'canceled' | null;
/** Supported apps configure existing channel content. Creation stays with the owning host/core. */
export declare class TeamsAddTabDialog extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        open: {
            type: BooleanConstructor;
        };
        client: {
            attribute: boolean;
        };
        channelId: {
            attribute: boolean;
        };
        channelName: {
            attribute: boolean;
        };
        files: {
            attribute: boolean;
        };
        add: {
            attribute: boolean;
        };
        app: {
            state: boolean;
        };
        query: {
            state: boolean;
        };
        selectedKey: {
            state: boolean;
        };
        name: {
            state: boolean;
        };
        url: {
            state: boolean;
        };
        error: {
            state: boolean;
        };
        postToChannel: {
            state: boolean;
        };
    };
    open: boolean;
    client: TeamsClient | null;
    channelId: string;
    channelName: string;
    files: FileEntry[];
    add: AddTab | null;
    app: AppId | null;
    query: string;
    selectedKey: string;
    name: string;
    url: string;
    error: string;
    postToChannel: boolean;
    private owner;
    private context;
    private contextName;
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(changed: PropertyValues<this>): void;
    private close;
    /** The browser reports a close late: one that a reopened dialog has overtaken is not a close. */
    private closed;
    private get current();
    private eligible;
    private get selected();
    private availableLabel;
    private choose;
    private submit;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsAddTabDialog: import("../../index.js").Definer;
export {};
