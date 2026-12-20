import { type PropertyValues } from 'lit';
import { type CalendarMode, type MeetingView } from 'ooxml-core/teams';
import { TeamsElement } from './base.js';
/**
 * A Teams-style calendar: a time grid for the work week, the full week or one day in the viewer's
 * zone, with Today, previous and next, and the view switch. Overlapping meetings share a column.
 * Properties: `meetings` (core `MeetingView[]`), `zone` (default: this device's), `now` (the
 * clock, for tests), `mode`. Events: `office-calendar-open` `{ meetingId, start, recurrenceId? }`,
 * `office-calendar-new` `{ start }` (a click on an empty slot, or the New meeting button), and
 * `office-calendar-mode` `{ mode }`.
 */
export declare class OfficeUiCalendarView extends TeamsElement {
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
        mode: {
            type: StringConstructor;
            reflect: boolean;
        };
        anchor: {
            state: boolean;
        };
        tick: {
            state: boolean;
        };
    };
    meetings: MeetingView[];
    zone: string;
    now: number;
    mode: CalendarMode;
    anchor: number;
    tick: number;
    private timer;
    private scrolled;
    private resize;
    constructor();
    private clock;
    connectedCallback(): void;
    protected hostLabel(): string;
    disconnectedCallback(): void;
    protected updated(): void;
    /** Start the day at 8:00, once the grid has a size. */
    private scrollToWorkday;
    protected willUpdate(changed: PropertyValues<this>): void;
    private setMode;
    private range;
    private newAt;
    private slotStart;
    private newFromToolbar;
    protected render(): import("lit").TemplateResult<1>;
    private hourLabel;
    private dayHead;
    private column;
}
export declare const defineCalendarView: import("../index.js").Definer;
