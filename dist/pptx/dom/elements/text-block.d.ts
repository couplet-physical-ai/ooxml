import type { CssStyleMap, ElementAnimationState, RenderParagraph } from '../../index.js';
/**
 * Render an element's rich text (paragraphs of styled runs with bullet
 * markers + hanging indents) into a `.pptxv-text` block. The paragraph model
 * is built by the shared, framework-agnostic `buildParagraphs`; this module is
 * pure DOM assembly (vanilla port of Vue's `SlideTextBlock.vue`).
 */
export declare function renderTextBlock(doc: Document, paragraphs: RenderParagraph[], textStyle: CssStyleMap, 
/**
 * Owning element id + live sub-element animation states, supplied only while
 * presenting. A staged text build (PowerPoint's "Animate text: By letter")
 * needs the rendered text split to match its per-character sub-animations,
 * otherwise the whole box just fades as one.
 */
build?: {
    elementId: string;
    states: ReadonlyMap<string, ElementAnimationState> | undefined;
}): HTMLElement;
//# sourceMappingURL=text-block.d.ts.map