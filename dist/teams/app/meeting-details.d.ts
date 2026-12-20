import { type PropertyValues } from 'lit';
import { type MeetingView } from 'ooxml-core/teams';
import { TeamsDialog } from './dialog-base.js';
/** What an edit or cancel applies to in a repeating meeting. */
export type MeetingScope = 'occurrence' | 'series';
/** The detail of `teams-meeting-edit` and `teams-meeting-cancel`. */
export interface MeetingChange {
    meetingId: string;
    scope: MeetingScope;
    /** The original start of the opened occurrence. */
    recurrenceId: number;
}
/**
 * A meeting's details with its actions. Properties: `open`, `meeting`, `occurrenceStart` (the
 * occurrence that was opened), `occurrenceId` (its original series start), `zone` (the viewer's),
 * `channelName`. Emits `teams-meeting-join`,
 * `teams-meeting-chat`, `teams-meeting-ics` (all `{ meetingId }`; the export event is cancelable
 * when the host cannot start a download), `teams-meeting-edit` and
 * `teams-meeting-cancel` (`{ meetingId, scope, recurrenceId }`; a repeating meeting first asks
 * whether the change is for this event or the series) and `teams-dialog-close`.
 */
export declare class TeamsMeetingDetails extends TeamsDialog {
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        meeting: {
            attribute: boolean;
        };
        occurrenceStart: {
            type: NumberConstructor;
        };
        occurrenceId: {
            type: NumberConstructor;
        };
        zone: {
            type: StringConstructor;
        };
        channelName: {
            type: StringConstructor;
        };
        pending: {
            state: boolean;
        };
        scope: {
            state: boolean;
        };
        icsFailed: {
            state: boolean;
        };
    };
    meeting: MeetingView | null;
    occurrenceStart: number;
    occurrenceId: number | undefined;
    zone: string;
    channelName: string;
    pending: 'edit' | 'cancel' | null;
    scope: MeetingScope;
    icsFailed: boolean;
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    private exportIcs;
    private emit;
    /** Edit or cancel: a repeating meeting asks which events first. */
    private change;
    private backFromScope;
    private finish;
    private endText;
    private scopeChoice;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsMeetingDetails: import("../../index.js").Definer;
