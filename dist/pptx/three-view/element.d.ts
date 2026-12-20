import type { TextStyleAnimationDescriptor } from '../render/animation-text-style-resolve.js';
import type { ChartPartRef } from '../render/chart-view-model.js';
import type { ThreeViewOverflow, ThreeViewSpec, ThreeViewState } from './types.js';
/** The element's tag name. */
export declare const THREE_VIEW_TAG = "pptx-three-view";
/** Marker attribute every connected view carries (export clones are found by it). */
export declare const THREE_VIEW_MARKER_ATTR = "data-pptx-three-view";
/** Public shape of the element (for binding type declarations). */
export interface PptxThreeViewElement extends HTMLElement {
    spec: ThreeViewSpec | null;
    interactive: boolean;
    selectedPart: ChartPartRef | null;
    textStyle: TextStyleAnimationDescriptor | undefined;
    readonly state: ThreeViewState;
    /** The 2D canvas the scene is drawn onto (for export/snapshot). */
    readonly canvas: HTMLCanvasElement | null;
    /**
     * How far {@link canvas} reaches past the element box, as fractions of it
     * (a turned scene-style SmartArt; see `view-overflow.ts`).
     */
    readonly overflowInsets: ThreeViewOverflow;
    /** Draw any pending frame now. */
    flush: () => void;
}
/**
 * Register `<pptx-three-view>` (idempotent; a no-op outside the browser).
 * Every binding calls this once before rendering the element.
 */
export declare function defineThreeViewElement(registry?: CustomElementRegistry): void;
//# sourceMappingURL=element.d.ts.map