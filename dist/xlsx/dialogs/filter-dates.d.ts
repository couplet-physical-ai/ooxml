/** `YYYY-MM-DD` to a whole-day serial, or undefined for an empty or invalid value. */
export declare function dateInputToSerial(value: string, date1904: boolean): number | undefined;
/** A stored serial as `YYYY-MM-DD` ('' when it is not a number). */
export declare function serialToDateInput(serial: string, date1904?: boolean): string;
