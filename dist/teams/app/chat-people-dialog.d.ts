import { type PropertyValues } from 'lit';
import { type ChatView, type ContactView } from 'ooxml-core/teams';
import { TeamsDialog } from './dialog-base.js';
/**
 * The people of a chat: who is in it, rename (groups), add and remove people, leave (groups).
 * Properties: `open`, `chat`, `contacts`. Emits `teams-chat-rename` `{ id, name }`,
 * `teams-chat-add` `{ id, userIds }`, `teams-chat-remove` `{ id, userId }`,
 * `teams-chat-leave` `{ id }` and `teams-dialog-close`.
 */
export declare class TeamsChatPeopleDialog extends TeamsDialog {
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        chat: {
            attribute: boolean;
        };
        contacts: {
            attribute: boolean;
        };
        moderator: {
            type: BooleanConstructor;
        };
        name: {
            state: boolean;
        };
        adding: {
            state: boolean;
        };
    };
    chat: ChatView | null;
    contacts: ContactView[];
    /** Only a moderator removes somebody else; anybody may leave (the server enforces both). */
    moderator: boolean;
    name: string;
    adding: string[];
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsChatPeopleDialog: import("../../index.js").Definer;
