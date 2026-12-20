import type { PptxElement } from 'ooxml-core/pptx';
/** Options for {@link applyRenderedElementAccessibility}. */
export interface RenderedElementAccessibilityOptions {
    /**
     * True when this stage is a RUNNING slide show, which marks it so
     * {@link PRESENTATION_HIT_TEST_CSS} can make its scenery pointer-
     * transparent (only action shapes, media transport and links stay
     * clickable, exactly as in PowerPoint).
     */
    presenting?: boolean;
}
/** Apply the shared role and accessible-name model at a rendered stage boundary. */
export declare function applyRenderedElementAccessibility(stage: ParentNode, elements: readonly PptxElement[], options?: RenderedElementAccessibilityOptions): number;
//# sourceMappingURL=element-accessibility-dom.d.ts.map