import type { OfficeOptionCategory, OfficeOptionValues, OfficeOptionsLabels } from '../../../dialog/options-dialog.js';
import type { ViewerOptions, ViewerOptionsGroupId } from './viewer-options.js';
import type { ViewerOptionsTabDefinition } from './viewer-options-controls.js';
/**
 * PowerPoint's File > Options as data for the shared `office-ui-options-dialog`: the schema tabs
 * (`VIEWER_OPTIONS_TABS`, after the host's customisation) become `OfficeOptionCategory` records,
 * and the options store becomes the flat `<group>.<key>` values record the dialog edits. No DOM
 * and no framework: every binding mounts the same element and only supplies the product panes
 * (themes, fonts, languages, Customize Ribbon, Quick Access Toolbar, Add-ins, AI) through the
 * slots named here.
 *
 * @module render/options/options-dialog-model
 */
/** Translate a dictionary key into the active display language. */
export type OptionsTranslate = (key: string) => string;
/** Synthetic category appended after the schema tabs when the host configured an assistant. */
export declare const AI_OPTIONS_CATEGORY = "ai";
/** Slot of a bespoke pane that fills a whole category (Customize Ribbon, Add-ins, AI, ...). */
export declare function optionsPaneSlot(categoryId: string): string;
/** Slot of a bespoke block under a section's rows (`section.special`, or `language`). */
export declare function optionsBlockSlot(name: string): string;
/** Key of a primitive option in the dialog's values record. */
export declare function optionValueKey(group: ViewerOptionsGroupId, key: string): string;
/** Inverse of {@link optionValueKey}; `null` when the key has no group. */
export declare function parseOptionValueKey(valueKey: string): {
    group: ViewerOptionsGroupId;
    key: string;
} | null;
/** Every primitive option as `<group>.<key>`; lists (hidden tabs, command ids) are not edited here. */
export declare function flattenViewerOptions(options: ViewerOptions): OfficeOptionValues;
/** The dialog's categories: the schema tabs in PowerPoint's order, then AI when it is on. */
export declare function buildPptxOptionCategories(tabs: readonly ViewerOptionsTabDefinition[], t: OptionsTranslate, showAi: boolean): OfficeOptionCategory[];
/** The dialog's translatable chrome. */
export declare function pptxOptionsLabels(t: OptionsTranslate): OfficeOptionsLabels;
//# sourceMappingURL=options-dialog-model.d.ts.map