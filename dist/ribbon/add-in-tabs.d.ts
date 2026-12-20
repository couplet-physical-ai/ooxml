/**
 * Ribbon add-in tabs: tabs a host application adds after the product's own, as an Office add-in
 * does (Visio's and Excel's ACROBAT tab). The host describes each tab with plain data; every
 * product editor exposes the list as its `ribbonAddIns` property and renders it with
 * `syncRibbonAddIns`, so one descriptor works in every editor. An add-in command never reaches
 * the product's own command router: it runs its `run` callback and is announced with the
 * `office-ribbon-add-in` event, which leaves the editor's shadow tree. The descriptor itself is
 * DOM-free and lives in `ooxml-core/ribbon`, so the binding contracts in the core share it.
 */
import { type RibbonAddInCommandDetail, type RibbonAddInTab } from 'ooxml-core/ribbon';
export { RIBBON_ADD_IN_EVENT, type RibbonAddInCommand, type RibbonAddInCommandDetail, type RibbonAddInGroup, type RibbonAddInTab, } from 'ooxml-core/ribbon';
/**
 * Defines the shared elements an add-in panel is built from. A product whose own ribbon uses
 * other controls (Word's is hand-built) never registered them, and an undefined
 * `office-ui-button` is an empty, inert tag: the panel would show nothing.
 */
export declare function defineRibbonAddInElements(registry: CustomElementRegistry | undefined): void;
/** Bubbling and composed, dispatched from the ribbon when an add-in command is chosen. */
export type OfficeRibbonAddInEvent = CustomEvent<RibbonAddInCommandDetail>;
export interface RibbonAddInOptions {
    /** Class of each tab panel, for products that style their own panels (`ribbon-content`). */
    panelClass?: string;
    /** Wraps the groups of a panel, for products whose panels hold one toolbar row. */
    wrap?: (doc: Document, tab: RibbonAddInTab, groups: HTMLElement[]) => HTMLElement[];
}
declare const MANIFEST_TABS: unique symbol;
declare const TAB_INPUTS: unique symbol;
type AddInRibbon = HTMLElement & {
    [MANIFEST_TABS]?: readonly RibbonAddInTab[];
    [TAB_INPUTS]?: {
        tabs: readonly RibbonAddInTab[];
        options: RibbonAddInOptions;
    };
};
export declare function syncInstalledRibbonTabs(ribbon: AddInRibbon, tabs: readonly RibbonAddInTab[]): void;
/**
 * Shows `tabs` as the add-in panels of `ribbon` (an `office-ui-ribbon`), after the product's own
 * panels and in the given order. A tab whose id is empty, repeated or already a product tab is
 * skipped, so an add-in can never replace a built-in tab. The selected tab is kept when it still
 * exists. Returns the ids that are shown.
 *
 * The panels are rebuilt only when something visible changed. A framework that passes a new
 * array with new `run` callbacks on every render therefore keeps its panels (and an open
 * drop-down), and a command always runs the callback of the latest descriptor.
 */
export declare function syncRibbonAddIns(ribbon: AddInRibbon, tabs: readonly RibbonAddInTab[], options?: RibbonAddInOptions): string[];
