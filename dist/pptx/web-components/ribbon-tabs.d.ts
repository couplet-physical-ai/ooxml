import type { RibbonAddInTab } from '../../ribbon/add-in-tabs.js';
import type { RibbonTabRowState } from '../render/index.js';
/** The `pptx-ui-ribbon-tabs` element as a binding sees it. */
export interface PptxUiRibbonTabsElement extends HTMLElement {
    state: RibbonTabRowState | undefined;
    /** The tabs as drawn. */
    tabButtons(): HTMLButtonElement[];
    setInstalledAddInTabs(tabs: readonly RibbonAddInTab[]): void | Promise<void>;
}
/**
 * The tab buttons of every `pptx-ui-ribbon-tabs` under `root` (they live in its shadow root), for
 * tests and for code that looks a tab up by its label.
 */
export declare function ribbonTabButtons(root: ParentNode): HTMLButtonElement[];
/** The first tab under `root` that matches `selector` (any tab by default), or null. */
export declare function ribbonTab(root: ParentNode, selector?: string): HTMLButtonElement | null;
/**
 * `pptx-ui-ribbon-tabs`: the PowerPoint ribbon tab row, the shared `office-ui-ribbon` (the tab row
 * Word, Excel and Visio draw) under the pptx tag, with the pptx token bridge. Controlled through
 * `state` (`buildRibbonTabRow`): the element never changes the selection itself. Events:
 * `tab-select` `{ tab, kind }` (a click, or the arrow keys, Home and End on the tabs) and
 * `collapse-toggle` (a double click on a tab other than File). Light-DOM children with
 * `slot="actions"` sit at the right end of the row (Record, Comments and Share, Ribbon Display
 * Options).
 */
export declare function definePptxRibbonTabs(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-tabs.d.ts.map