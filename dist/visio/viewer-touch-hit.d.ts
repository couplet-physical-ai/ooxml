import type { ViewerState } from './controller.js';
/** A thin connector or line within the finger's reach, when the touch landed beside it. */
export declare function nearbyShape(viewport: HTMLElement, svg: SVGSVGElement, event: PointerEvent, selected: ViewerState['selectedShapes']): SVGGElement | null;
