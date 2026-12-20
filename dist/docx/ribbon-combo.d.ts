import type { RibbonAction } from './ribbon-action.js';
export declare const FONT_FAMILIES: string[];
/**
 * The Font box entries for `families` (the host's `fontFamilies`, else Word's list): blanks and
 * repeats left out, in the given order.
 */
export declare function fontFamilyItems(families?: readonly string[]): string[];
/**
 * Offers the host's `customization.fontFamilies` (none: Word's list) in the ribbon's Font box.
 * Only the offered names change: a document's own fonts still show and apply, and any family can
 * still be typed.
 */
export declare function setFontFamilyItems(toolbar: HTMLElement, families?: readonly string[]): void;
/** Word's font size ladder, offered in the list; any size from 1 to 1638 pt can be typed. */
export declare const FONT_SIZES: number[];
/** The size a typed value means, or null when it is not a valid point size. */
export declare function parseFontSize(text: string): number | null;
/** Family names are kept to what Word stores in `w:rFonts`: a single plain name. */
export declare function parseFontFamily(text: string): string | null;
export interface ComboInput extends HTMLInputElement {
    /** Entries offered by the drop-down, in order; the current value is added when it is missing. */
    comboItems: string[];
}
/**
 * Word's editable combo box: type a value and press Enter (or leave the box) to apply it, or pick
 * from the list. The input carries the control's name and `value`; the caret button opens the list.
 * `preview` draws each list entry in its own face (font names).
 */
export declare function comboBox(label: string, items: readonly string[], parse: (text: string) => string | null, action: (value: string) => RibbonAction, options?: {
    preview?: boolean;
    className?: string;
}): HTMLDivElement;
/** Shows `value` in a combo (or blank when the selection mixes values) and lists it if it is new. */
export declare function setComboValue(input: ComboInput, value: string | null): void;
