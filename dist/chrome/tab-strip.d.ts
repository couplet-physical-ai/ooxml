import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
export interface OfficeTab {
    id: string;
    label: string;
    /** Tooltip; defaults to the label. */
    title?: string;
    /** Tabs only reorder within their own group (Visio keeps background pages after the others). */
    group?: string;
}
export type OfficeTabReorderEvent = CustomEvent<{
    id: string;
    index: number;
}>;
export type OfficeTabSelectEvent = CustomEvent<{
    id: string;
}>;
/**
 * Bottom document tabs (Visio pages, Excel sheets). Set `tabs` (`OfficeTab[]`) and `selected`
 * (a tab id). Labels are inserted as text. The previous/next buttons and arrow, Home and End
 * keys move the selection; the tab list uses a roving tabindex. User selection emits
 * `office-tab-select` `{ id }` (cancelable); setting properties never emits.
 * Attributes: `label` (tab list name, default "Tabs"), `previous-label` and `next-label`
 * (step button names, default "Previous" and "Next"), `disabled`, and `add-label` to show an
 * add button after the tabs (Insert Page, New Sheet) that emits `office-command`
 * `{ command: 'tab-add' }`; `add-disabled` and `add-title` disable and explain it. The
 * `after-tabs` slot sits between the tabs and the add button (Visio's All pages list), and the
 * `reorderable` attribute lets a pointer (mouse, pen or touch) drag a tab along the strip: past a
 * small threshold an insertion marker shows the gap, Escape cancels, and releasing emits
 * `office-tab-reorder` `{ id, index }` (the tab's new index) without moving anything itself; the
 * host reorders its model and sets `tabs` again. A tab with a `group` only drops within that group.
 * Set `horizontal-keys-only` to leave Up and Down to the browser.
 * The `plain` attribute draws the selected tab as bold accent text without a box, as Visio does.
 */
export declare class OfficeUiTabStrip extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        selected: {
            type: StringConstructor;
            noAccessor: boolean;
        };
        label: {
            type: StringConstructor;
        };
        previousLabel: {
            attribute: string;
            type: StringConstructor;
        };
        nextLabel: {
            attribute: string;
            type: StringConstructor;
        };
        addLabel: {
            attribute: string;
            type: StringConstructor;
        };
        addTitle: {
            attribute: string;
            type: StringConstructor;
        };
        addDisabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        reorderable: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        horizontalKeysOnly: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
    };
    label: string | null;
    previousLabel: string | null;
    nextLabel: string | null;
    addLabel: string | null;
    addTitle: string | null;
    addDisabled: boolean;
    disabled: boolean;
    reorderable: boolean;
    horizontalKeysOnly: boolean;
    private disposeDrag;
    private items;
    private picked;
    constructor();
    get tabs(): OfficeTab[];
    set tabs(value: readonly OfficeTab[]);
    get selected(): string;
    set selected(id: string | null);
    private index;
    private move;
    private choose;
    private onListClick;
    private onKey;
    connectedCallback(): void;
    disconnectedCallback(): void;
    private wireDrag;
    protected firstUpdated(_changed: PropertyValues<this>): void;
    /** Only a new selection or tab list scrolls the selected tab into view (it forces layout). */
    protected updated(changed: PropertyValues): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTabStrip: import("../index.js").Definer;
