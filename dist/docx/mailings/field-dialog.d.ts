import { type MailMergeFieldMapping } from 'ooxml-core/docx/mail-merge';
import type { TextRun } from 'ooxml-core/docx';
import type { EditorLocale } from '../localization.js';
import { type MailingsDialog } from './dialog.js';
export declare function fieldDialog(dialog: MailingsDialog, locale: EditorLocale, fields: readonly string[], insert: (runs: TextRun[]) => void): void;
export declare function matchFieldsDialog(dialog: MailingsDialog, locale: EditorLocale, fields: readonly string[], current: readonly MailMergeFieldMapping[], apply: (mappings: MailMergeFieldMapping[]) => void): void;
export declare function nativeFieldDialog(dialog: MailingsDialog, locale: EditorLocale, kind: 'address' | 'greeting', fields: readonly string[], mappings: readonly MailMergeFieldMapping[], insert: (runs: TextRun[]) => void): void;
export declare function rulesDialog(dialog: MailingsDialog, locale: EditorLocale, fields: readonly string[], insert: (runs: TextRun[]) => void): void;
