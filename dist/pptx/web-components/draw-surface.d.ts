import type { InkCoordinate, SlideInkStroke } from 'ooxml-core/pptx/editor/ink';
export declare function drawOverlay(stage: HTMLElement): SVGSVGElement;
export declare function inkOverlayPath(svg: SVGSVGElement, points: readonly InkCoordinate[]): SVGPathElement;
export declare function setInkOverlayPoints(path: SVGPathElement, points: readonly InkCoordinate[]): void;
export declare function paintLassoSelection(svg: SVGSVGElement, selected: readonly SlideInkStroke[]): void;
export declare function createLassoGesturePath(svg: SVGSVGElement, points: readonly InkCoordinate[]): SVGPathElement;
/** Read layout once at pointerdown for the lifetime of a gesture. */
export declare function captureStagePoint(stage: HTMLElement): (event: PointerEvent) => InkCoordinate;
//# sourceMappingURL=draw-surface.d.ts.map