import { nothing } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import type { LoadedPresentation } from 'ooxml-ui/pptx/dom';
/** An embedded reading surface over the shared PowerPoint DOM renderer. */
export declare class TeamsPresentationPreview extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        data: {
            state: boolean;
        };
        slide: {
            state: boolean;
        };
        warnings: {
            state: boolean;
        };
        availableWidth: {
            state: boolean;
        };
        availableHeight: {
            state: boolean;
        };
        fontCss: {
            state: boolean;
        };
    };
    data: LoadedPresentation | null;
    slide: number;
    warnings: string[];
    availableWidth: number;
    availableHeight: number;
    fontCss: string;
    private renderer;
    private registry;
    private stageNode;
    private observer;
    private resizeFrame;
    private fontUrls;
    /** Releases the shown deck's fonts from the shared glyph-outline cache. */
    private releaseOutlineFonts;
    private generation;
    private detachOutlineFonts;
    constructor();
    load(bytes: Uint8Array): Promise<void>;
    private stopMedia;
    private clear;
    disconnectedCallback(): void;
    private showSlide;
    private move;
    private navigate;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineTeamsPresentationPreview: import("../../index.js").Definer;
