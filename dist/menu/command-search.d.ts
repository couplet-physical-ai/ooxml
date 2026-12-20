import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
/** One searchable command: label and optional keywords; disabled commands show their reason. */
export interface OfficeSearchCommand {
    id: string;
    label: string;
    keywords?: string;
    /** Where the command lives, shown under the label (for example "Home › Paragraph"). */
    description?: string;
    disabled?: boolean;
    title?: string;
}
/**
 * Office's "Tell me what you want to do" box. Set `commands` (`OfficeSearchCommand[]`); typing
 * lists up to `limit` (default 8) matches by label or keywords in a top-layer listbox.
 * ArrowUp/Down move, Enter or click run an enabled match (`office-command` `{ command }`),
 * Escape closes then clears. Disabled matches stay visible with their reason. Attributes:
 * `placeholder`, `label` (accessible name), `limit`. Setting `commands` never emits.
 */
export declare class OfficeUiCommandSearch extends OfficeElement {
    static shadowRootOptions: {
        clonable?: boolean;
        customElementRegistry?: CustomElementRegistry | null;
        mode: ShadowRootMode;
        serializable?: boolean;
        slotAssignment?: SlotAssignmentMode;
        delegatesFocus: boolean;
    };
    static styles: import("lit").CSSResult[];
    static properties: {
        placeholder: {
            type: StringConstructor;
        };
        label: {
            type: StringConstructor;
        };
        limit: {
            type: StringConstructor;
        };
        found: {
            state: boolean;
        };
        active: {
            state: boolean;
        };
        isOpen: {
            state: boolean;
        };
    };
    placeholder: string | null;
    label: string | null;
    limit: string | null;
    found: OfficeSearchCommand[];
    active: number;
    isOpen: boolean;
    private items;
    private readonly uid;
    constructor();
    get commands(): OfficeSearchCommand[];
    set commands(value: readonly OfficeSearchCommand[]);
    disconnectedCallback(): void;
    private get input();
    private get list();
    private search;
    private hide;
    private move;
    private choose;
    private onKey;
    /** The listbox is a top-layer popover below the field: show or hide it as `isOpen` changes. */
    protected updated(changed: PropertyValues<this>): void;
    private optionTemplates;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineCommandSearch: import("../index.js").Definer;
