import { type PropertyValues, type TemplateResult } from 'lit';
import { OfficeElement } from '../base.js';
import { type OfficeOptionControl, type OfficeOptionValue, type OfficeOptionValues } from './options-controls.js';
/**
 * Office File > Options dialog. Products describe their categories as data; the element renders
 * the category list, the pane and Reset/Cancel/OK, and reports the edited values. Generalised from
 * pptx-viewer's `VIEWER_OPTIONS_SCHEMA` dialog (render/options) so every viewer shares one, in the
 * same arrangement: a category rail, a headline, small uppercase section titles and rows with the
 * label at the start and the control at the end.
 */
export { clampOptionNumber, type OfficeOptionChoice, type OfficeOptionControl, type OfficeOptionValue, type OfficeOptionValues, } from './options-controls.js';
export interface OfficeOptionSection {
    id: string;
    title: string;
    description?: string;
    controls: readonly OfficeOptionControl[];
    /** An immediate command, independent of the settings draft. */
    action?: {
        label: string;
        run(): void;
    };
    /**
     * The product supplies a block of its own under this section's rows (PowerPoint's theme
     * picker): put an element with `slot="<this value>"` in the dialog and it shows there while
     * the category is open.
     */
    slot?: string;
}
export interface OfficeOptionCategory {
    id: string;
    label: string;
    /** Headline at the top of the pane. */
    description?: string;
    sections: readonly OfficeOptionSection[];
    /** The whole category is not available yet; the pane explains why. */
    disabled?: string;
    /**
     * The product supplies this pane itself (Customize Ribbon): put an element with
     * `slot="pane-<id>"` in the dialog and it shows under the sections while the category is open.
     */
    custom?: boolean;
}
/** Translatable chrome of the dialog (English when unset). */
export interface OfficeOptionsLabels {
    ok: string;
    cancel: string;
    reset: string;
    categories: string;
    close: string;
}
/** Emitted on OK with every value and the keys that changed. */
export type OfficeOptionsChangeEvent = CustomEvent<{
    values: OfficeOptionValues;
    changed: string[];
}>;
/**
 * `<office-ui-options-dialog>`: set `categories` and `values`, then `show()` (or the `open`
 * attribute). Edits stay in a draft until OK, which emits `office-options-change` and closes;
 * Cancel, Escape and the close button discard them and emit `office-options-cancel`. "Reset all options" (shown when `defaults` is
 * set) puts the defaults in the draft. `heading` defaults to "Options"; `labels` translates the
 * buttons.
 *
 * `live` is PowerPoint's behaviour: every edit applies at once (there is no draft), OK, Escape
 * and the close button keep the edits and Cancel emits `office-options-cancel` for the host to
 * restore its snapshot. "Reset all options" then only emits `office-options-reset`; the host
 * resets and sets `values` again. Live or not, every edit emits `office-option-input` (key and
 * value) and selecting a category emits `office-options-category`.
 *
 * `custom-body` hands the whole body to the host: the frame, heading and close button stay, and
 * whatever the host puts in `slot="body"` replaces the category rail, the pane and the footer.
 * The close button and Escape then behave as they do without it (OK when `live`, else Cancel).
 */
export declare class OfficeUiOptionsDialog extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        live: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        customBody: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        heading: {
            type: StringConstructor;
        };
        categories: {
            attribute: boolean;
        };
        defaults: {
            attribute: boolean;
        };
        labels: {
            attribute: boolean;
        };
        active: {
            state: boolean;
        };
    };
    open: boolean;
    live: boolean;
    customBody: boolean;
    heading: string | null;
    categories: readonly OfficeOptionCategory[];
    defaults: OfficeOptionValues | null;
    labels: Partial<OfficeOptionsLabels>;
    active: string;
    private committed;
    private draftValues;
    constructor();
    get draft(): OfficeOptionValues;
    get values(): OfficeOptionValues;
    set values(value: OfficeOptionValues);
    /** The selected category id. */
    get category(): string;
    set category(id: string);
    show(): void;
    /** Closes without applying: the draft is dropped and `office-options-cancel` is emitted. */
    close(): void;
    private commit;
    private resetAll;
    /** Panes the product slots in sit outside the dialog's own focus trap: let Tab walk through them. */
    private onPaneKey;
    private onNavKey;
    /** Native controls and popups follow the theme: dark when `--office-background` is dark. */
    private syncColorScheme;
    protected updated(changed: PropertyValues<this>): void;
    protected willUpdate(changed: PropertyValues<this>): void;
    set(key: string, next: OfficeOptionValue): void;
    private pane;
    protected render(): TemplateResult<1>;
    private layout;
}
export declare const defineOptionsDialog: import("../index.js").Definer;
