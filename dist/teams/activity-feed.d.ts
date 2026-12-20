import { type ActivityFilter, type ActivityItem } from 'ooxml-core/teams';
import { TeamsElement } from './base.js';
/** "14:05" today, "Yesterday" or a short date otherwise. */
export declare function activityTime(ts: number, now?: number, locale?: string): string;
/**
 * The Teams Activity feed: filter pills (All, Unread, Mentions, Replies, Reactions), a list of
 * what happened to you, newest first, and Mark all as read. Properties: `items` (from
 * `TeamsState.activity`), `filter`, `selectedId`. Events (bubbling, composed):
 * `office-activity-open` `{ id }`, `office-activity-read` `{ id, read }` (the per-row toggle),
 * `office-activity-read-all` `{}` and `office-activity-filter` `{ filter }`.
 * Message text is rendered as text only.
 */
export declare class OfficeUiActivityFeed extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        items: {
            attribute: boolean;
        };
        filter: {
            type: StringConstructor;
            reflect: boolean;
        };
        selectedId: {
            type: StringConstructor;
            attribute: string;
        };
        keyboardShortcuts: {
            type: BooleanConstructor;
            attribute: string;
        };
    };
    items: ActivityItem[];
    filter: ActivityFilter;
    selectedId: string;
    /** Expose key hints when the host handles Activity shortcuts for this feed. */
    keyboardShortcuts: boolean;
    constructor();
    private get unread();
    private focusCurrentFilterFrom;
    protected render(): import("lit").TemplateResult<1>;
    private row;
}
export declare const defineActivityFeed: import("../index.js").Definer;
