import { OfficeElement } from '../base.js';
/**
 * Office's File view (backstage): a navigation column and one page per item. Generalised from
 * pptx-viewer's `BACKSTAGE_NAV` model (render/backstage.ts) and the Visio viewer's backstage.
 */
export interface OfficeBackstageItem {
    id: string;
    label: string;
    /** Items in the footer group sit at the bottom of the column (Account, Options). */
    group?: 'footer';
    disabled?: boolean;
    /** Tooltip, for example why an item is disabled. */
    title?: string;
}
/** An item was chosen; cancelable (`preventDefault()` keeps the current page). */
export type OfficeBackstageSelectEvent = CustomEvent<{
    id: string;
}>;
export type OfficeBackstageCloseEvent = CustomEvent<{
    reason: 'back' | 'escape' | 'api';
}>;
/**
 * `<office-ui-backstage>`: set `items`, put one light-DOM child per page with
 * `data-backstage-page="<id>"`, then `show(id)`. Choosing an item emits `office-backstage-select`
 * and, unless prevented, shows its page; items without a page (Save, Close) only emit. Back and
 * Escape emit a cancelable `office-backstage-close` and close. Attributes: `open`, `selected`,
 * `label` (default "File"), `back-label`. Nav buttons carry `data-backstage-item`.
 */
export declare class OfficeUiBackstage extends OfficeElement {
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
        items: {
            attribute: boolean;
        };
        label: {
            type: StringConstructor;
        };
        backLabel: {
            attribute: string;
            type: StringConstructor;
        };
        selected: {
            type: StringConstructor;
            noAccessor: boolean;
        };
    };
    open: boolean;
    items: readonly OfficeBackstageItem[];
    label: string | null;
    backLabel: string | null;
    private picked;
    constructor();
    /** The controls Tab visits while open, in order: back, the navigation, then the shown page. */
    private tabStops;
    /** Keeps Tab inside the open File view: past the last control it returns to the first. */
    private trapTab;
    get selected(): string;
    set selected(id: string | null);
    /** Open on a page (default: the selected one) and focus its item. */
    show(page?: string): void;
    /** Close without asking (emits `office-backstage-close` with reason `api`). */
    close(): void;
    private page;
    private button;
    private choose;
    private requestClose;
    private onNavClick;
    /** Exactly the selected page of the light DOM shows. */
    private syncPages;
    protected updated(): void;
    private item;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineBackstage: import("../index.js").Definer;
