import { type MeetingView } from 'ooxml-core/teams';
import { TeamsElement } from './base.js';
/**
 * The Calendar app's side list: meetings in the next two weeks grouped by day, each with its time
 * and a Join button once it is near or live. Properties: `meetings`, `zone`, `now` (the clock, for
 * tests). Emits `office-agenda-open` `{ meetingId, start, recurrenceId? }`, `office-agenda-join` `{ meetingId }`
 * and `office-agenda-new` `{}`.
 */
export declare class OfficeUiCalendarAgenda extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        meetings: {
            attribute: boolean;
        };
        zone: {
            type: StringConstructor;
        };
        now: {
            type: NumberConstructor;
        };
    };
    meetings: MeetingView[];
    zone: string;
    now: number;
    private refreshTimer;
    constructor();
    connectedCallback(): void;
    disconnectedCallback(): void;
    protected render(): import("lit").TemplateResult<1>;
    private row;
}
export declare const defineCalendarAgenda: import("../index.js").Definer;
