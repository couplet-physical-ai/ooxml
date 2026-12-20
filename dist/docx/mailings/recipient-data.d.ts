import { type MailMergeData, type MailMergeRecord } from 'ooxml-core/docx/mail-merge';
import type { RecipientCsvDelimiter } from './recipient-preferences.js';
/**
 * What the editor accepts from one recipient source. Delimited text is read in 1 MiB slices and
 * never held whole; the records themselves stay in memory, so the caps bound that memory: at most
 * 32 Mi characters of values and 4 million values (for example 100,000 records of 40 fields).
 * An Excel workbook is a zip package that has to be read whole, so its file is capped lower.
 */
export declare const RECIPIENT_LIMITS: {
    readonly delimitedBytes: number;
    readonly workbookBytes: number;
    readonly records: 100000;
    readonly fields: 255;
    readonly cells: 4000000;
    readonly characters: number;
    readonly valueLength: 16384;
};
/** A file's text, decoded as UTF-8 one slice at a time. */
export declare function fileTextChunks(file: Blob, size?: number): AsyncGenerator<string>;
export declare function readRecipientFile(file: File, csvDelimiter?: RecipientCsvDelimiter): Promise<MailMergeData>;
/** Copies the provider's records and places the same limits on all sources. */
export declare function snapshotRecipients(input: MailMergeData): MailMergeData;
export interface RecipientSelection {
    excluded: Set<MailMergeRecord>;
    filter: string;
    filterField: string;
    sortField: string;
    descending: boolean;
}
export declare function allRecipients(): RecipientSelection;
export declare function recipientText(record: MailMergeRecord, field: string): string;
export declare function recipientMatches(record: MailMergeRecord, fields: readonly string[], term: string, locale: string): boolean;
export declare function selectedRecipients(data: MailMergeData, settings: RecipientSelection, locale: string, showExcluded?: boolean): MailMergeData;
