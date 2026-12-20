import type { MailMergeData } from 'ooxml-core/docx/mail-merge';
import { type RecipientCsvDelimiter } from './recipient-preferences.js';
export interface RecipientReadRequest {
    file: File;
    delimiter: RecipientCsvDelimiter;
}
/** Parses local data off the editor thread where module workers are available. */
export declare function readLocalRecipients(file: File): Promise<MailMergeData>;
