/** The 6 x 7 grid of days that shows `month`, weeks starting on Sunday. */
export declare function calendarDays(year: number, month: number): Date[];
/**
 * Opens the calendar under `anchor`. `selected` marks the current value and sets the month shown;
 * `language` is a BCP 47 tag for month and weekday names.
 */
export declare function openCalendarPopover(anchor: HTMLElement, selected: Date | undefined, language: string, choose: (date: Date) => void): void;
