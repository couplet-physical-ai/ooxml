import { TeamsElement } from './base.js';
export interface ChannelRow {
    id: string;
    name: string;
    topic?: string;
    kind?: 'channel' | 'direct';
    unread?: number;
    /** Someone is in a call in this channel. */
    live?: boolean;
}
/**
 * The team and its channels, like the Teams navigation tree. Properties: `heading` (the team
 * name), `channels`, `selectedId`. Emits `office-channel-select` `{ id }` and
 * `office-channel-create` `{}` (the host asks for a name). Unread channels are bold with a count.
 */
export declare class OfficeUiChannelList extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        heading: {
            type: StringConstructor;
        };
        channels: {
            attribute: boolean;
        };
        selectedId: {
            type: StringConstructor;
            attribute: string;
        };
        collapsed: {
            state: boolean;
        };
    };
    heading: string;
    channels: ChannelRow[];
    selectedId: string;
    collapsed: boolean;
    constructor();
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineChannelList: import("../index.js").Definer;
