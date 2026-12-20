import type { ChatView } from 'ooxml-core/teams';
import { TeamsElement } from './base.js';
/**
 * The Chat app's list: 1:1 and group chats, most recent first, with presence on the avatar, the
 * last message and an unread badge. Properties: `chats` (core `ChatView[]`), `selectedId`.
 * Emits `office-chat-select` `{ id }` and `office-chat-new` `{}` (the host asks who to chat with).
 */
export declare class OfficeUiChatSidebar extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        chats: {
            attribute: boolean;
        };
        selectedId: {
            type: StringConstructor;
            attribute: string;
        };
    };
    chats: ChatView[];
    selectedId: string;
    constructor();
    protected render(): import("lit").TemplateResult<1>;
    private row;
}
export declare const defineChatSidebar: import("../index.js").Definer;
