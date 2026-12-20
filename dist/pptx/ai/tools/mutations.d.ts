/**
 * Pure, in-place mutation helpers used inside slides updaters. Each operates on
 * a single (already cloned) element or slide so it is safe to call from an
 * updater passed to {@link PptxAiBridge.applySlidesUpdate} / the proposal store.
 *
 * The field vocabulary mirrors the `pptx-viewer-mcp` element tools so behaviour
 * is consistent between the MCP server and the in-viewer assistant.
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { PptxAiElementUpdate } from '../bridge.js';
/** Apply geometry + style updates to one element in place. */
export declare function applyElementUpdate(el: PptxElement, u: PptxAiElementUpdate): void;
/** Apply text + font updates when the element carries text. */
export declare function applyTextUpdate(el: PptxElement, u: PptxAiElementUpdate): void;
/** Apply fill/stroke updates when the element carries a shape style. */
export declare function applyShapeStyleUpdate(el: PptxElement, u: PptxAiElementUpdate): void;
/** Renumber slides 1..n after an insertion / deletion / reorder. */
export declare function renumberSlides(slides: {
    slideNumber: number;
}[]): void;
//# sourceMappingURL=mutations.d.ts.map