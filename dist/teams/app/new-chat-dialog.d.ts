import { type PropertyValues } from 'lit';
import { type ContactView } from 'ooxml-core/teams';
import { TeamsDialog } from './dialog-base.js';
/**
 * New chat: pick one person for a 1:1 chat, or several for a group chat with an optional name.
 * Properties: `open`, `contacts`, `create(userIds, name)` (true when the chat was made).
 * Emits `teams-dialog-close`.
 */
export declare class TeamsNewChatDialog extends TeamsDialog {
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        contacts: {
            attribute: boolean;
        };
        create: {
            attribute: boolean;
        };
        selected: {
            state: boolean;
        };
        name: {
            state: boolean;
        };
        issue: {
            state: boolean;
        };
    };
    contacts: ContactView[];
    create: ((userIds: string[], name: string) => boolean) | undefined;
    selected: string[];
    name: string;
    issue: string;
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    private submit;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsNewChatDialog: import("../../index.js").Definer;
