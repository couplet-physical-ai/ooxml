import { nothing } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import type { PinnedMessage } from 'ooxml-core/teams';
/**
 * The pinned bar at the top of a channel, like Teams: the newest pin on one line and a count that
 * expands the full list. Properties: `pinned` (newest first). Events (bubbling, composed):
 * `teams-pinned-open` `{ messageId }` (jump to the message) and `teams-pinned-unpin` `{ messageId }`.
 */
export declare class TeamsPinnedBar extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        pinned: {
            attribute: boolean;
        };
        expanded: {
            state: boolean;
        };
    };
    pinned: PinnedMessage[];
    expanded: boolean;
    constructor();
    private emit;
    private unpin;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineTeamsPinnedBar: import("../../index.js").Definer;
