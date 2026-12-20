import type { LabelDimensions } from 'ooxml-core/docx/mail-merge';
import type { MailingsLabel } from './strings.js';
export type LabelUnit = 'in' | 'cm';
/**
 * The top left corner of the sheet, as Word's Label Details draws it: the page edge, the first
 * labels across and down, and the top margin, side margin, pitches, label width and height marked
 * with their names. Values that cannot be drawn (empty, negative) draw as zero.
 */
export declare function labelPreview(d: LabelDimensions, t: (label: MailingsLabel) => string, unit: LabelUnit): SVGSVGElement;
