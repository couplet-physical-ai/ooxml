import type { Command } from 'ooxml-core/xlsx/ui';
/** Today's date or the current time (to the minute) as a serial, in local wall time. */
export declare function nowSerial(kind: 'date' | 'time', now?: Date): number;
export declare function insertNowCommands(): Command[];
