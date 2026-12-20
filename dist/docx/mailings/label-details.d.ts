import type { LabelDimensionIssue, LabelDimensions, LabelSpec } from 'ooxml-core/docx/mail-merge';
import { type MailingsDialog } from './dialog.js';
import type { MailingsLabel } from './strings.js';
import type { EditorLocale } from '../localization.js';
import { type LabelUnit } from './label-preview.js';
export interface LabelDetailsEngine {
    labelDimensionIssue(d: LabelDimensions): LabelDimensionIssue | null;
    labelDimensions(spec: LabelSpec, name?: string): LabelDimensions;
    customLabelSpec(d: LabelDimensions): LabelSpec;
    labelPageSizes: ReadonlyArray<readonly [id: string, width: number, height: number]>;
}
export declare const ISSUE_TEXT: Record<LabelDimensionIssue | 'duplicate', MailingsLabel>;
export interface LabelDetailsOptions {
    /** The dimensions to start from. */
    start: LabelDimensions;
    unit: LabelUnit;
    /** False shows a catalogue product: the values can be read but not changed. */
    editable: boolean;
    /** The names already taken by other custom labels, lower-cased. */
    taken: ReadonlySet<string>;
    save(spec: LabelSpec): void;
}
/**
 * Word's Label Details (New Label and Details): the label name, the margins, pitches and label
 * size, the number across and down and the page size, beside a preview of the sheet's top left
 * corner that follows the values. OK is refused, with Word's reason, until the labels fit the page.
 */
export declare function labelDetailsDialog(dialog: MailingsDialog, engine: LabelDetailsEngine, locale: EditorLocale, options: LabelDetailsOptions): void;
