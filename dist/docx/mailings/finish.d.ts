import { type MailMergeData } from 'ooxml-core/docx/mail-merge';
import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorCore } from '../editor-core.js';
import type { LocalizationKey } from '../localization.js';
import { type MailingsDialog } from './dialog.js';
import { type MergeDestination } from './workflow-dialogs.js';
type ShowDialog = (title: LocalizationKey, build: (dialog: MailingsDialog) => void) => void;
export declare function finishWorkflow(core: EditorCore, recipients: MailMergeData, destination: MergeDestination, show: ShowDialog, current: () => boolean, print: (document: DocumentModel) => void): Promise<void>;
export {};
