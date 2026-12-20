import type { LabelSpec } from 'ooxml-core/docx/mail-merge';
/** The localStorage key of the custom labels made with New Label. */
export declare const CUSTOM_LABELS_KEY = "ooxml.docx.customLabels";
/**
 * The custom labels on this device, as Word keeps them for every document. Without browser
 * storage they last until the page closes.
 */
export declare function readCustomLabels(parse: (value: unknown) => LabelSpec[]): LabelSpec[];
export declare function writeCustomLabels(labels: readonly LabelSpec[]): void;
