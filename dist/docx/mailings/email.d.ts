import { type DocumentModel } from 'ooxml-core/docx';
import { type MailMergeData, type MailMergeOptions } from 'ooxml-core/docx/mail-merge';
import type { EditorCore } from '../editor-core.js';
import { type MailingsDialog } from './dialog.js';
import type { MailMergeEmailProvider } from './email-provider.js';
import type { MailingsLabel } from './strings.js';
type EmailFormat = 'text' | 'html' | 'docx';
interface EmailSelection {
    column: string;
    subject: string;
    format: EmailFormat;
}
export declare function emailUnavailable(core: EditorCore, data: MailMergeData): MailingsLabel | undefined;
export declare function emailDialog(dialog: MailingsDialog, core: EditorCore, data: MailMergeData, apply: (selection: EmailSelection) => void): void;
export declare function prepareEmailMerge(model: DocumentModel, data: MailMergeData, selection: EmailSelection, options: MailMergeOptions): {
    issues: import("ooxml-core/docx/mail-merge").MailMergeIssue[];
    documents: {
        recordNumber: number;
        document: DocumentModel;
    }[];
    jobs: {
        to: string | undefined;
        document: DocumentModel;
        recordNumber: number;
    }[];
};
type EmailJob = ReturnType<typeof prepareEmailMerge>['jobs'][number];
export declare function reviewMailDrafts(dialog: MailingsDialog, jobs: readonly EmailJob[], subject: string): void;
export declare function reviewProviderEmail(dialog: MailingsDialog, jobs: readonly EmailJob[], selection: EmailSelection, confirm: () => void): void;
export declare function deliverEmail(core: EditorCore, provider: MailMergeEmailProvider, jobs: readonly EmailJob[], selection: EmailSelection, current: () => boolean): Promise<{
    sent: number;
    error?: unknown;
}>;
export {};
