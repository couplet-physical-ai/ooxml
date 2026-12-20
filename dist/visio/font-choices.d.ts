import type { VisioDocument } from 'ooxml-core/visio';
/**
 * The families the Font box and Font dialog offer: the fonts the drawing already uses first, then
 * the shared catalogue every Office product lists, so a new drawing still has fonts to pick. A
 * family the drawing does not list yet is added to its font table when it is applied.
 */
export declare function visioFontChoices(document: VisioDocument | null | undefined): string[];
