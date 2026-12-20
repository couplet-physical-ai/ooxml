import type { LabelOptions, LabelSpec } from 'ooxml-core/docx/mail-merge';
import type { EditorLocale } from '../localization.js';
import type { MailingsDialog } from './dialog.js';
import { type LabelDetailsEngine } from './label-details.js';
import type { MailingsLabel } from './strings.js';
export interface LabelsEngine extends LabelDetailsEngine {
    labelVendors: readonly string[];
    searchLabels(query: string, vendor?: string): LabelSpec[];
    parseCustomLabels(value: unknown): LabelSpec[];
    CUSTOM_LABEL_VENDOR: string;
}
export interface LabelsDialogContext {
    locale: EditorLocale;
    /** Opens a dialog over this one (Label Details). */
    nested(title: MailingsLabel, build: (dialog: MailingsDialog) => void): void;
}
/** "2.63 in × 1 in" on a Letter sheet, "63.5 mm × 38.1 mm" on a metric one. */
export declare function labelSize(spec: LabelSpec): string;
/**
 * Word's Labels and Label Options: a vendor, a product found by number, the label text and a full
 * page or single label. New Label and Details open Label Details; custom labels are listed under
 * their own vendor and kept on this device.
 */
export declare function labelsDialog(dialog: MailingsDialog, engine: LabelsEngine, merge: boolean, apply: (options: LabelOptions) => void, context: LabelsDialogContext): void;
