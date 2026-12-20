import type { PresentToolbarIntent, PresentToolbarViewState } from '../render/index.js';
export type PresentToolbarRequestEvent = CustomEvent<PresentToolbarIntent>;
export interface PptxUiPresentToolbarElement extends HTMLElement {
    state: PresentToolbarViewState;
    /** Close an open colour palette, e.g. when the host auto-hides the bar. */
    closePalettes(): void;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-present-toolbar': PptxUiPresentToolbarElement;
    }
}
/**
 * The floating slide-show toolbar: previous/next with a counter, the elapsed
 * readout, the annotation tools with their colour palettes, Blackboard, Clear,
 * the optional presenter-view toggle and End. It renders from the shared
 * `PRESENT_TOOLBAR_CONTROLS` inventory and keeps each control's
 * `data-pptx-present-control` id. Hosts keep the auto-hide wrapper, the
 * annotation model and every effect; each activation emits one bubbling,
 * composed `present-toolbar-request` intent. Palettes are element state: they
 * close on a tool choice, a swatch pick, Blackboard, an outside mousedown and
 * `closePalettes()`. On a narrow screen (`PRESENT_TOOLBAR_COMPACT_QUERY`) the tools in
 * `PRESENT_TOOLBAR_COLLAPSIBLE` fold into a panel opened by a More button
 * (`data-pptx-present-more`, not an inventory slot), so the bar fits a phone; tool
 * choices, an outside press, Escape and `closePalettes()` close that panel too.
 * The host is the toolbar: it carries `data-pptx-present-toolbar`,
 * `role="toolbar"` and its accessible name.
 */
export declare function definePptxPresentToolbar(registry: CustomElementRegistry): void;
//# sourceMappingURL=present-toolbar.d.ts.map