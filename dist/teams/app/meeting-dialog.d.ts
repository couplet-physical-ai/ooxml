import { type PropertyValues } from 'lit';
import { type ContactView, type MeetingFormInput, type MeetingView } from 'ooxml-core/teams';
import { TeamsDialog } from './dialog-base.js';
import { type RepeatSelection } from './repeat-text.js';
interface LocalDateTime {
    text: string;
    instant: number;
}
/** `2026-10-15T14:30`, the value of a datetime-local input, in this device's zone. */
export declare function toLocalInput(ms: number): string;
/**
 * Schedule or edit a meeting. Properties: `open`, `meeting` (null to schedule), `start` (the
 * prefilled start, 0 for the next half hour; the opened occurrence when editing one), `occurrence`
 * (the original start of the one occurrence of a repeating meeting to edit: only its time, title
 * and details), `contacts`, `channels` (for a channel meeting), `save(form, id?, occurrence?)`
 * (true when stored). Emits `teams-dialog-close`.
 */
export declare class TeamsMeetingDialog extends TeamsDialog {
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        meeting: {
            attribute: boolean;
        };
        start: {
            type: NumberConstructor;
        };
        occurrence: {
            type: NumberConstructor;
        };
        contacts: {
            attribute: boolean;
        };
        channels: {
            attribute: boolean;
        };
        save: {
            attribute: boolean;
        };
        meetingTitle: {
            state: boolean;
        };
        description: {
            state: boolean;
        };
        startTime: {
            state: boolean;
        };
        endTime: {
            state: boolean;
        };
        repeatChoice: {
            state: boolean;
        };
        endMode: {
            state: boolean;
        };
        untilText: {
            state: boolean;
        };
        countText: {
            state: boolean;
        };
        channelId: {
            state: boolean;
        };
        attendees: {
            state: boolean;
        };
        issue: {
            state: boolean;
        };
    };
    meeting: MeetingView | null;
    start: number;
    occurrence: number;
    contacts: ContactView[];
    channels: {
        id: string;
        name: string;
    }[];
    save: ((form: MeetingFormInput, id?: string, occurrence?: number) => boolean) | undefined;
    meetingTitle: string;
    description: string;
    startTime: LocalDateTime;
    endTime: LocalDateTime;
    repeatChoice: RepeatSelection;
    endMode: 'never' | 'date' | 'count';
    untilText: string;
    countText: string;
    channelId: string;
    attendees: string[];
    issue: string;
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    private moveStart;
    /** The zone the series is defined in: the organizer's for an existing meeting, else this device's. */
    private zone;
    /**
     * The repeat to store. A weekday ordinal that no longer fits the start date (the start moved)
     * becomes the first one that does.
     */
    private repeatToStore;
    private validCount;
    private untilTime;
    private validUntil;
    /** The end of the repeat to store: a count, the end of a day, or none (null clears an old end). */
    private recurrenceEnd;
    private submit;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsMeetingDialog: import("../../index.js").Definer;
export {};
