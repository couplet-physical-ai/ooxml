import type { RibbonGroupId } from '../render/customization/ribbon-control-ids.js';
import type { PictureRibbonState } from './picture-ribbon-state.js';
export interface PptxContextualRibbonElement extends HTMLElement {
    group: RibbonGroupId | undefined;
    state: PictureRibbonState | undefined;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-contextual-ribbon': PptxContextualRibbonElement;
    }
}
export declare function definePptxContextualRibbon(registry: CustomElementRegistry): void;
//# sourceMappingURL=contextual-ribbon.d.ts.map