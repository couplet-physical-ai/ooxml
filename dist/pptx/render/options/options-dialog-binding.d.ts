import type { OfficeOptionCategory, OfficeOptionValues, OfficeOptionsLabels } from '../../../dialog/options-dialog.js';
import { type ViewerRegionContext } from '../customization/customization-regions.js';
import { type ResolvedCustomization } from '../customization/customization-resolve.js';
import { type OptionsTranslate } from './options-dialog-model.js';
import type { ViewerOptionPrimitive, ViewerOptions, ViewerOptionsGroupId } from './viewer-options.js';
/** The members of `<office-ui-options-dialog>` the binding drives. */
export interface PptxOptionsDialogElement extends HTMLElement {
    categories: readonly OfficeOptionCategory[];
    values: OfficeOptionValues;
    defaults: OfficeOptionValues | null;
    labels: Partial<OfficeOptionsLabels>;
    heading: string | null;
    category: string;
    live: boolean;
    /** The host's `dialog.options` region replaces the rail, panes and footer. */
    customBody: boolean;
    show(): void;
}
/** What the dialog asks of the viewer; each binding maps these onto its own store or callbacks. */
export interface PptxOptionsDialogHost {
    /** The viewer's root when Options is rendered outside it. */
    editor?: HTMLElement | null;
    /** One edit, applied at once (File > Options is live; Cancel restores the snapshot). */
    setOption(group: ViewerOptionsGroupId, key: string, value: ViewerOptionPrimitive): void;
    /** Cancel: put back the options the dialog opened with. */
    restoreOptions(options: ViewerOptions): void;
    /** Reset all options to the defaults. */
    resetOptions(): void;
    /** OK, Escape, the close button or Cancel: unmount the dialog. */
    close(): void;
    /** The selected category changed (render that category's slotted panes). */
    categoryChanged?(id: string): void;
}
/** Everything the dialog renders from; call {@link PptxOptionsDialogBinding.sync} when it changes. */
export interface PptxOptionsDialogInput {
    options: ViewerOptions;
    /** Active-language translator; a new function (or `languageKey`) re-labels the open dialog. */
    t: OptionsTranslate;
    languageKey?: string;
    customization: ResolvedCustomization;
    /** An "AI" category is offered for the chat-log export. */
    aiEnabled: boolean;
    /**
     * The binding's region context (any `region`; `close` is ignored). When the host replaced
     * `dialog.options`, its renderer fills the dialog body with this context plus the options
     * model; without a context the built-in body stays.
     */
    regionContext?: ViewerRegionContext | null;
}
export interface PptxOptionsDialogBinding {
    sync(input: PptxOptionsDialogInput): void;
    dispose(): void;
}
/**
 * Connects a `<office-ui-options-dialog live>` to a viewer: sets its categories, labels and
 * values, applies each edit through the host at once, restores the opening snapshot on Cancel and
 * resets on "Reset all options". Every binding mounts the element when File > Options opens and
 * calls this once; the panes only PowerPoint has (themes, fonts, languages, Customize Ribbon, Quick
 * Access Toolbar, Add-ins, AI) are slotted into the element by the binding.
 */
export declare function bindPptxOptionsDialog(dialog: PptxOptionsDialogElement, host: PptxOptionsDialogHost, initialCategory?: string): PptxOptionsDialogBinding;
//# sourceMappingURL=options-dialog-binding.d.ts.map