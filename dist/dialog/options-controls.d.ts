import { type TemplateResult } from 'lit';
import { type OrderedListLabels } from './options-ordered-list.js';
/**
 * The controls of the shared File > Options dialog. Pure templates over a draft record, so the
 * dialog element stays about state and layout.
 */
export type OfficeOptionValue = boolean | number | string;
export type OfficeOptionValues = Record<string, OfficeOptionValue>;
export interface OfficeOptionChoice {
    value: string;
    label: string;
}
interface OptionBase {
    /** Key into the values record. */
    key: string;
    label: string;
    /** Optional "(i)" tooltip, as Office's info bubbles. */
    info?: string;
    /** Renders indented under the preceding control. */
    indent?: boolean;
    /** Shown disabled with this reason, for settings the product cannot honour yet. */
    disabled?: string;
    /** Enabled only while the toggle with this key is on (Excel's iterative calculation fields). */
    enabledBy?: string;
}
export type OfficeOptionControl = (OptionBase & {
    kind: 'toggle';
}) | (OptionBase & {
    kind: 'select';
    choices: readonly OfficeOptionChoice[];
}) | (OptionBase & {
    kind: 'number';
    min: number;
    max: number;
    step?: number;
    unit?: string;
}) | (OptionBase & {
    kind: 'text';
    maxLength?: number;
}) | (OptionBase & {
    kind: 'ordered-list';
    /** The draft stores a comma-separated list of unique, comma-free choice values. */
    choices: readonly OfficeOptionChoice[];
} & OrderedListLabels);
/** Clamp a number edit into range; `undefined` when it is not a finite number. */
export declare function clampOptionNumber(raw: string, min: number, max: number): number | undefined;
export interface OptionRowHost {
    readonly draft: OfficeOptionValues;
    set(key: string, value: OfficeOptionValue): void;
}
export declare function optionRow(host: OptionRowHost, control: OfficeOptionControl): TemplateResult;
export {};
