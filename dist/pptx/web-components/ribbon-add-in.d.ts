import { type RibbonAddInTab } from '../render/ribbon-add-ins.js';
export interface PptxUiRibbonAddInElement extends HTMLElement {
    /** The host's tab to draw; null draws nothing. */
    tab: RibbonAddInTab | null;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-add-in': PptxUiRibbonAddInElement;
    }
}
/**
 * `pptx-ui-ribbon-add-in`: the body of a host's ribbon tab (`ribbonAddIns`). Set `tab`; the
 * element draws its groups through the keyed `pptx-ui-ribbon-section`, so they look like every
 * other PowerPoint tab, and it runs a chosen command itself: the `run` callback of the latest
 * descriptor, then a bubbling, composed `office-ribbon-add-in` event (`{ tab, command }`). The
 * command never reaches the viewer's own `command-request` handling. Every binding renders this
 * one element, so none of them builds add-in controls.
 */
export declare function definePptxRibbonAddIn(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-add-in.d.ts.map