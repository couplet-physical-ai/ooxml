import { OfficeElement } from '../base.js';
import { type OfficeRibbonTabItem, type RibbonTab } from './ribbon-tab-model.js';
export type { OfficeRibbonTabItem } from './ribbon-tab-model.js';
/** Emitted when the user picks a tab; cancelable (`preventDefault()` keeps the current tab). */
export type OfficeRibbonSelectEvent = CustomEvent<{
    tab: string;
}>;
/**
 * `<office-ui-ribbon>`: the Office tab row (Quick Access Toolbar, File, tabs, search) over the
 * tab panels. Panels are light-DOM children carrying `data-ribbon-tab` (id), `data-label` and
 * optionally `data-tab-keytip`; the element builds the tabs from them, keeps exactly one panel
 * visible and moves between tabs with the arrow keys, Home and End. Slots: `quick-access`,
 * `search`, `end` (after the tabs) and `actions` (pushed to the right end of the tab row, before
 * the collapse button: Office's editing mode, Comments and Share). Attributes: `selected`, `label` (tab list name), `file-label` (default "File"),
 * `no-file`, `file-expanded`, `file-keytip`. A panel with `data-tab-hidden` keeps its content but has
 * no tab (a contextual tab, or one a customisation removed); if it was selected, the first
 * remaining tab takes over. `data-contextual` on a panel tints its tab (`--office-ribbon-contextual`),
 * for tools that apply to the selection, such as a table's. Events: `office-ribbon-select` `{ tab }`
 * (cancelable) and `office-ribbon-file` when File is activated.
 *
 * `collapsible` adds Office's collapse button: `collapsed` hides the panels, a click on a tab then
 * shows its panel over the content (`peek`) until Escape, a command or a click elsewhere. Ctrl+F1 and
 * a double click on a tab toggle it. `collapse-label` names the button. Event:
 * `office-ribbon-collapse` `{ collapsed }`.
 *
 * `items` (a property) switches the element to a tab row only: the tabs come from the list, in its
 * order, and the element leaves its children alone (it neither hides panels nor reads tabs off them).
 * `selected` is then the selected item's id, or empty when it names none, and a click on the
 * selected tab fires `office-ribbon-select` too.
 */
export declare class OfficeUiRibbon extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        selected: {
            type: StringConstructor;
            noAccessor: boolean;
        };
        label: {
            type: StringConstructor;
        };
        fileLabel: {
            attribute: string;
            type: StringConstructor;
        };
        noFile: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        fileExpanded: {
            attribute: string;
            type: StringConstructor;
        };
        fileKeytip: {
            attribute: string;
            type: StringConstructor;
        };
        collapsible: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        collapsed: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        peek: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        collapseLabel: {
            attribute: string;
            type: StringConstructor;
        };
        items: {
            attribute: boolean;
        };
        tabs: {
            state: boolean;
        };
    };
    label: string | null;
    fileLabel: string | null;
    noFile: boolean;
    fileExpanded: string | null;
    fileKeytip: string | null;
    collapsible: boolean;
    collapsed: boolean;
    peek: boolean;
    collapseLabel: string | null;
    items: readonly OfficeRibbonTabItem[] | null;
    tabs: RibbonTab[];
    private readonly tabCue;
    private chosen;
    constructor();
    get selected(): string;
    set selected(tab: string | null);
    /**
     * Focus the File button (for example when the backstage it opened closes); the selected tab
     * when `no-file` removed File.
     */
    focusFile(): void;
    /** Focus the selected tab. */
    focusTab(): void;
    /** The rendered tab button of `tab`, or null before the first render. */
    tabButton(tab: string): HTMLButtonElement | null;
    /** The rendered File button, or null before the first render and while `no-file` hides it. */
    fileButton(): HTMLButtonElement | null;
    /**
     * Hide or show the tab of panel `tab` for one reason (`contextual`, `custom`, ...). The tab shows
     * only while no reason hides it, so a table's tools and a customisation do not undo each other.
     */
    setTabHidden(tab: string, reason: string, hidden: boolean): void;
    private panels;
    /** The panels that have a tab: those not marked `data-tab-hidden`. */
    private shown;
    /** Read the tabs off the panels (on connection and whenever the slotted panels change). */
    private build;
    /** The user's own collapse choice; it wins over the automatic one on short viewports. */
    private userCollapsed;
    private shortQuery;
    /** Collapses to the tab row on a short viewport (phone landscape) unless the user chose. */
    private applyAuto;
    private setCollapsed;
    private onOutside;
    private onTabDoubleClick;
    /** A command run from an overlaid panel closes it; a menu opener keeps it open. */
    private onPanelClick;
    protected willUpdate(changed: Map<PropertyKey, unknown>): void;
    private choose;
    private onTabClick;
    /** Ctrl+F1 and Escape work from anywhere in the ribbon, panels included. */
    private onHostKey;
    private onKey;
    /** Rebuild the tab row when a panel's label or visibility flag changes. */
    private watcher;
    connectedCallback(): void;
    disconnectedCallback(): void;
    /** The selection and tab row the active tab was last scrolled into view for. */
    private revealed;
    /** Exactly one panel shows. */
    protected updated(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineRibbon: import("../index.js").Definer;
