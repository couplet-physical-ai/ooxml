import type { RibbonHomeFamily, RibbonHomeIntent, RibbonHomeViewState } from '../render/index.js';
import type { HomeLayoutArtwork } from './ribbon-home-layout.js';
export type RibbonHomeRequestEvent = CustomEvent<RibbonHomeIntent>;
/** Emitted when one of the element's own popovers opens or closes. */
export type RibbonHomePopupEvent = CustomEvent<{
    id: string;
    open: boolean;
}>;
export interface PptxUiRibbonHomeElement extends HTMLElement {
    state: RibbonHomeViewState;
    /** Draws a layout's real artwork inside a gallery tile; the host owns element rendering. */
    layoutArtwork: HomeLayoutArtwork | undefined;
    /** Wrapper (or button) of a control id. */
    anchor(id: string): HTMLElement | undefined;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-home-clipboard': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-font': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-paragraph': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-editing': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-add-ins': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-slides': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-drawing': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-arrange-align': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-arrange-flip': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-arrange-order': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-arrange-edit': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-font-picker': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-arrange-painter': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-arrange-shape': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-picture-size': PptxUiRibbonHomeElement;
        'pptx-ui-ribbon-home-chart-selection': PptxUiRibbonHomeElement;
    }
}
/** Controlled Home command strips; document edits stay with the host that listens. */
export declare function definePptxRibbonHome(registry: CustomElementRegistry, family: RibbonHomeFamily): void;
export declare const definePptxRibbonHomeClipboard: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeFont: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeParagraph: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeEditing: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeAddIns: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeSlides: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeDrawing: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeArrangeAlign: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeArrangeFlip: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeArrangeOrder: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeArrangeEdit: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeFontPicker: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeArrangePainter: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeArrangeShape: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomePictureSize: (registry: CustomElementRegistry) => void;
export declare const definePptxRibbonHomeChartSelection: (registry: CustomElementRegistry) => void;
//# sourceMappingURL=ribbon-home.d.ts.map