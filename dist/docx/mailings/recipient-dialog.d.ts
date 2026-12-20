import type { MailMergeData } from 'ooxml-core/docx/mail-merge';
import type { EditorLocale } from '../localization.js';
import { type MailingsDialog } from './dialog.js';
import { type RecipientSelection } from './recipient-data.js';
export declare function editRecipientList(dialog: MailingsDialog, locale: EditorLocale, data: MailMergeData, initial: RecipientSelection, apply: (settings: RecipientSelection) => void): void;
