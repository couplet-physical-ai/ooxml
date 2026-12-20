import { type OptionsContext } from './options-categories.js';
import type { OfficeOptionCategory } from './options-dialog.js';
declare const RULE_LABELS: {
    commonTypos: string;
    symbols: string;
    smartQuotes: string;
    dashes: string;
    fractions: string;
    autoLists: string;
};
export declare function proofingCategory(context: OptionsContext, settings: Readonly<Partial<Record<keyof typeof RULE_LABELS, boolean>>>, spelling: {
    key: string;
    info: string;
}): OfficeOptionCategory;
export {};
