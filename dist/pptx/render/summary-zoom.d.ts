/**
 * summary-zoom.ts: the framework-neutral tile model for an Office 2016 Summary
 * Zoom container, consumed by all five bindings.
 *
 * Every caption this module produces reaches the DOM (as a tile subtitle or an
 * `aria-label`), so it takes the binding's translator rather than hard-coding
 * English. The parameter is optional purely so existing callers keep
 * compiling; a viewer that omits it renders a French deck's zoom tiles in
 * English.
 *
 * @module render/summary-zoom
 */
import type { PptxSlide, ZoomPptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types.js';
/** Resolves a `pptx.*` key, interpolating `{{...}}` params when given. */
export type SummaryZoomTranslate = (key: string, params?: Record<string, string>) => string;
export interface SummaryZoomTargetInfo {
    slideNumber?: number | undefined;
    sectionName?: string | undefined;
    backgroundColor?: string | undefined;
    livePreview?: (transparent: boolean) => string | undefined;
}
export type SummaryZoomTargetLookup = (targetSlideIndex: number) => SummaryZoomTargetInfo | undefined;
/** Deck context shared by the Zoom tiles and the five native renderers. */
export declare function zoomTargetInfo(slide: PptxSlide | undefined, canvas?: CanvasSize): SummaryZoomTargetInfo | undefined;
/** Custom covers are immutable. Slide previews follow the current edited deck. */
export declare function zoomPreviewSource(zoom: Pick<ZoomPptxElement, 'zoomImageType' | 'zoomShowBackground' | 'imageData'>, target: SummaryZoomTargetInfo | undefined): string | undefined;
export interface SummaryZoomTileView {
    key: string;
    sectionId: string;
    targetSlideIndex: number;
    label: string;
    slideLabel: string;
    imageSrc?: string;
    backgroundColor: string;
    style: Record<string, string>;
    ariaLabel: string;
    /** This tile's own `zmPr/@returnToParent`; see {@link ZoomPptxElement.returnToParent}. */
    returnToParent: boolean;
    /** This tile's own `zmPr/@transitionDur` in milliseconds; see {@link ZoomPptxElement.transitionDurationMs}. */
    transitionDurationMs?: number;
}
export interface SummaryZoomView {
    layout: 'grid' | 'fixed';
    containerStyle: Record<string, string>;
    tiles: SummaryZoomTileView[];
    ariaLabel: string;
}
/**
 * Build the ordered, framework-neutral tile model for a Summary Zoom container.
 *
 * @param translate - The binding's translator; omit for English.
 */
export declare function buildSummaryZoomView(element: ZoomPptxElement, lookup?: SummaryZoomTargetLookup, translate?: SummaryZoomTranslate): SummaryZoomView | undefined;
/** Resolve a tile activation to its slide target without relying on DOM state. */
export declare function resolveSummaryZoomNavigation(view: SummaryZoomView | undefined, tileIndex: number): number | undefined;
//# sourceMappingURL=summary-zoom.d.ts.map