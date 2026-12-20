import type { RibbonAction } from './ribbon-action.js';
import { type RibbonIcon } from './ribbon-icons.js';
import type { ThemeColorReference } from 'ooxml-core/docx';
import { type LocalizationKey } from './localization-strings.js';
/** Building blocks for ribbon tabs: buttons, selects, labelled groups and rows. */
export declare const button: (label: string, text: string, action: RibbonAction | null, className?: string) => HTMLButtonElement;
export declare const select: (label: string, values: Array<[string, string]>, action: (value: string) => RibbonAction) => HTMLSelectElement;
/**
 * Word's dropdown command: an icon over a caption with a caret. The real `<select>` stays in the
 * DOM, transparent and covering the whole control, so the browser's native list opens on click,
 * assistive technology sees a combobox, and the editor keeps reading and writing `select.value`.
 * `compact` drops the caption, leaving an icon and caret (Word's Line and Paragraph Spacing);
 * `caption` shows a shorter text than the name, which must contain it (Word's Select).
 */
export declare const menuSelect: (label: string, icon: RibbonIcon, values: Array<[string, string]>, action: (value: string) => RibbonAction, options?: MenuOptions) => HTMLDivElement;
/**
 * A row-height command with its own dropdown, like Word's Find and Select: the main button runs
 * `main`; the caret opens a menu of related commands (a transparent select over the caret).
 */
export declare const splitInline: (main: HTMLButtonElement, menuLabel: string, values: Array<[string, string]>, action: (value: string) => RibbonAction) => HTMLDivElement;
type MenuOptions = {
    compact?: boolean;
    momentary?: boolean;
    inline?: boolean;
    caption?: string;
};
/** Wraps an existing select in the dropdown-command look (see `menuSelect`). */
export declare const menuAround: (control: HTMLSelectElement, label: string, icon: RibbonIcon, options?: MenuOptions) => HTMLDivElement;
/**
 * A labelled number field (Word's indent spinners). `label` is the name and, unless a shorter
 * `options.caption` is given (the name is then the tooltip), also the visible text.
 */
export declare const spinner: (label: string, action: (value: number) => RibbonAction, options: {
    min: number;
    max: number;
    step: number;
    caption?: string;
}) => HTMLLabelElement;
/** Word's dialog launcher: the small corner button of a group that opens its full dialog. */
export declare const launcher: (label: string, action: RibbonAction) => HTMLButtonElement;
export declare const group: (label: string, ...children: HTMLElement[]) => HTMLDivElement;
export declare const row: (...children: HTMLElement[]) => HTMLDivElement;
/**
 * An icon button. `large` stacks a caption under a 28px icon, as Word's big commands do. `label`
 * identifies the command and is its tooltip; `name`, a key whose text contains the caption, is its
 * accessible name when the label does not contain the caption in every locale.
 */
export declare const tool: (label: string, icon: RibbonIcon, action: RibbonAction | null, options?: {
    large?: boolean;
    inline?: boolean;
    caption?: string;
    name?: LocalizationKey;
    className?: string;
    unavailableReason?: LocalizationKey;
}) => HTMLButtonElement;
/** A stack of controls filling a group's height, such as Paste's Cut/Copy column. */
export declare const stack: (...children: HTMLElement[]) => HTMLDivElement;
/**
 * Word's split colour button: the main half applies the last chosen colour (shown as a bar under
 * the icon) and the caret opens a swatch popover. `choices` are `[value, English label]` pairs.
 */
export declare const colorSplit: (label: string, icon: RibbonIcon, choices: Array<[string, string]>, action: (value: string, theme?: ThemeColorReference) => RibbonAction, initial: string, grid?: {
    noneLabel?: string;
}) => HTMLDivElement;
/** Records `value` as the colour a split button applies next and draws it in the bar. */
export declare function setColorControl(main: HTMLElement, value: string): void;
export {};
