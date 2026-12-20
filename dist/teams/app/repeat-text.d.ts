import { type MeetingRepeat, type MonthlyBy } from 'ooxml-core/teams';
import { type TeamsI18n } from '../i18n/translator.js';
/** The repeat the dialog's select shows: one option per way a start date can repeat. */
export interface RepeatSelection {
    repeat: MeetingRepeat;
    monthlyBy: MonthlyBy;
    /** With `monthlyBy: 'weekday'`. */
    ordinal: number;
}
export declare const NO_REPEAT: RepeatSelection;
/** The select value of a repeat: `none`, `daily`, `weekly`, `monthly-date`, `monthly-3`, `yearly`. */
export declare const repeatValue: (r: RepeatSelection) => string;
export declare function parseRepeatValue(value: string): RepeatSelection;
/** The options of the Repeat select for a start date, with labels such as "Every month on day 15". */
export declare function repeatOptions(start: number, zone: string, i18n?: TeamsI18n): {
    value: string;
    label: string;
}[];
/** The sentence a meeting's details show: "Repeats every month on the third Tuesday". */
export declare function repeatText(m: {
    repeat: MeetingRepeat;
    monthlyBy?: MonthlyBy | undefined;
    ordinal?: number | undefined;
    start: number;
    zone: string;
}, i18n?: TeamsI18n): string;
