import type { PptxSlide, ZoomPptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types.js';
import type { RibbonZoom } from './ribbon-insert-state.js';
export interface ZoomChoice {
    slide: PptxSlide;
    index: number;
    sectionId?: string;
}
export declare function zoomChoices(slides: readonly PptxSlide[], sourceIndex: number, kind: RibbonZoom): ZoomChoice[];
export declare function createRibbonZoom(kind: RibbonZoom, targets: readonly (Pick<ZoomChoice, 'index' | 'sectionId'> & {
    preview: string;
    title: string;
})[], canvas: CanvasSize, name: string): ZoomPptxElement | undefined;
//# sourceMappingURL=ribbon-zoom-insert.d.ts.map