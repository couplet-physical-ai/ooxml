import type { CsvImportOptions } from 'ooxml-core/xlsx/load';
export declare const CSV_DEFAULTS: {
    leadingZeros: true;
    longNumbers: true;
    scientific: true;
    letterDates: true;
    reportConversions: true;
};
type CsvPreferences = {
    [K in keyof typeof CSV_DEFAULTS]: boolean;
};
export declare const CSV_OPTION_KEYS: ("leadingZeros" | "letterDates" | "longNumbers" | "reportConversions" | "scientific")[];
export declare const readCsvPreferences: () => CsvPreferences;
export declare const writeCsvPreferences: (value: CsvPreferences) => void;
/** The same preferences apply when opening a workbook and when importing a table. */
export declare function csvImportOptions(): CsvImportOptions;
export {};
