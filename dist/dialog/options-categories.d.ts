import type { OfficeOptionCategory, OfficeOptionControl, OfficeOptionSection, OfficeOptionsLabels } from './options-dialog.js';
/**
 * The File > Options categories every product shares, as builders over the product's translate
 * function (English keys, see `optionStrings` in `ooxml-core/i18n`). A product supplies the
 * settings it really honours and takes the rest from here: the Office category order, and the
 * honest "not available yet" panes for what it cannot do, so Word, Excel and Visio read like
 * PowerPoint's Options. Nothing here pretends to work.
 */
export interface OptionsContext {
    /** Product name for the `{product}` placeholders: "Word", "Excel", "Visio". */
    product: string;
    /** Display-language lookup; identity for English-only products. */
    t(text: string): string;
}
export type UnavailableKind = 'proofing' | 'language' | 'accessibility' | 'advanced' | 'ribbon';
interface UnavailableText {
    id: string;
    label: string;
    description: string;
    reason: string;
}
/** A pane's English text with `{product}` filled in, translated first. */
export declare function optionText(context: OptionsContext, text: string): string;
/**
 * A category the product cannot offer yet: it keeps its place in the list and says why. `text`
 * replaces the shared wording where a product has something more specific to say (its text goes
 * through `t` like the rest).
 */
export declare function unavailableCategory(context: OptionsContext, kind: UnavailableKind, text?: Partial<Pick<UnavailableText, 'description' | 'reason'>>): OfficeOptionCategory;
/** A disabled row for something Office offers that this product does not do yet. */
export declare function unavailableControl(context: OptionsContext, control: OfficeOptionControl, reason: string): OfficeOptionControl;
/** "User Interface options": Office's three display settings, none of which are drawn yet. */
export declare function userInterfaceSection(context: OptionsContext): OfficeOptionSection;
/** "Personalize your copy of Microsoft Office": the product's own name, theme and the like. */
export declare function personalizeSection(context: OptionsContext, controls: readonly OfficeOptionControl[], description?: string): OfficeOptionSection;
/** The dialog's own buttons in the product's language. */
export declare function optionsLabels(context: OptionsContext): OfficeOptionsLabels;
export {};
