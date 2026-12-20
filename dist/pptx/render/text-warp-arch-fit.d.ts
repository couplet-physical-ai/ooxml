import type { PptxTextWarpPreset, TextSegment, TextStyle } from 'ooxml-core/pptx';
import { type WarpParagraphLayout } from 'ooxml-core/drawingml';
export { archFitSweep, circleFitSweep, warpFitCapacity, warpFitScale, type WarpParagraphLayout, } from 'ooxml-core/drawingml';
/** The advance width (px) of a paragraph's runs as rendered, or `undefined` with nothing to measure with. */
export declare function measureWarpParagraphWidth(segments: readonly TextSegment[], elementStyle: TextStyle | undefined): number | undefined;
export declare function warpParagraphLayouts(preset: PptxTextWarpPreset, width: number, height: number, paragraphs: readonly {
    segments: readonly TextSegment[];
}[], adj: number | undefined, adj2: number | undefined, elementStyle: TextStyle | undefined): WarpParagraphLayout[];
//# sourceMappingURL=text-warp-arch-fit.d.ts.map