import type { MailMergePrompt } from 'ooxml-core/docx/mail-merge';
import type { EditorLocale } from '../localization.js';
import { type MailingsDialog } from './dialog.js';
export type ShowMergeDialog = (build: (dialog: MailingsDialog) => void) => void;
export declare function askMergePrompt(show: ShowMergeDialog, locale: EditorLocale, request: MailMergePrompt): Promise<string | undefined>;
