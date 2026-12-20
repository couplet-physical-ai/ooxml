export declare const RECIPIENT_DELIMITERS: readonly [{
    readonly value: 'auto';
    readonly label: 'Automatic';
}, {
    readonly value: ',';
    readonly label: 'Comma';
}, {
    readonly value: ';';
    readonly label: 'Semicolon';
}, {
    readonly value: '\t';
    readonly label: 'Tab';
}];
export type RecipientCsvDelimiter = (typeof RECIPIENT_DELIMITERS)[number]['value'];
export declare const DEFAULT_RECIPIENT_DELIMITER = "auto";
export declare const readRecipientDelimiter: () => "\t" | "," | ";" | "auto";
export declare function writeRecipientDelimiter(value: unknown): void;
