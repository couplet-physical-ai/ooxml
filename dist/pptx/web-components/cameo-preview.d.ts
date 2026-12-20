import { OfficeElement } from '../../base.js';
export declare class PptxUiCameoPreview extends OfficeElement {
    #private;
    static styles: import("lit").CSSResult[];
    static properties: {
        active: {
            state: boolean;
        };
        pending: {
            state: boolean;
        };
        unavailable: {
            state: boolean;
        };
        cameraLabel: {
            type: StringConstructor;
            attribute: string;
        };
        unavailableLabel: {
            type: StringConstructor;
            attribute: string;
        };
    };
    cameraLabel?: string;
    unavailableLabel?: string;
    private active;
    private pending;
    private unavailable;
    disconnectedCallback(): void;
    render(): import("lit").TemplateResult<1>;
}
export declare function definePptxCameoPreview(registry: CustomElementRegistry): void;
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-cameo-preview': PptxUiCameoPreview;
    }
}
//# sourceMappingURL=cameo-preview.d.ts.map