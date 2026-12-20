import type { RibbonGroupView } from '../render/ribbon-command-view.js';
export interface PptxUiRibbonSectionElement extends HTMLElement {
    groups: readonly RibbonGroupView[];
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-section': PptxUiRibbonSectionElement;
    }
}
/**
 * `pptx-ui-ribbon-section`: the shared keyed `office-ui-ribbon-section` building pptx groups
 * and commands, so the `data-ribbon-group` / `data-ribbon-control` customization ids and the
 * existing intent events stay unchanged.
 */
export declare function definePptxRibbonSection(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-section.d.ts.map