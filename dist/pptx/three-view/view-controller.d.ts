/**
 * Mount lifecycle for one hosted 3D view: load `three` and the scene module,
 * mount the scene against a canvas + overlay, register it with the shared
 * renderer host, and tear it down. The `<pptx-three-view>` element is a thin
 * shell around this; keeping the logic here keeps it testable without
 * custom-element registration.
 *
 * Swapping specs never flashes: the previous scene keeps drawing until the
 * replacement has mounted, then the two are exchanged in one step.
 *
 * @module three-view/view-controller
 */
import type { TextStyleAnimationDescriptor } from '../render/animation-text-style-resolve.js';
import type { ChartPartRef } from '../render/chart-view-model.js';
import type { ThreeViewOverflow, ThreeViewSceneEvent, ThreeViewSize, ThreeViewSpec, ThreeViewState } from './types.js';
/** What the controller needs from its host element. */
export interface ThreeViewControllerOptions {
    canvas: HTMLCanvasElement;
    overlay: HTMLElement;
    eventTarget: HTMLElement;
    measure: () => ThreeViewSize;
    isVisible: () => boolean;
    onState: (state: ThreeViewState) => void;
    onSceneEvent: (event: ThreeViewSceneEvent) => void;
    /** The scene now draws this far past the element box (see `view-overflow.ts`). */
    onOverflow?: (overflow: ThreeViewOverflow) => void;
}
/** Drives one view. */
export declare class ThreeViewController {
    private readonly opts;
    private host;
    private mounted;
    private token;
    private size;
    private overflow;
    private interactive;
    private selectedPart;
    private textStyle;
    constructor(opts: ThreeViewControllerOptions);
    /** Mount `spec` (or clear the view for `null`). */
    setSpec(spec: ThreeViewSpec | null): Promise<void>;
    /** Re-measure; resizes the scene and redraws when anything changed. */
    remeasure(force?: boolean): void;
    /** Read the mounted scene's overflow and report a change to the element. */
    private syncOverflow;
    requestRender(): void;
    setInteractive(on: boolean): void;
    setSelectedPart(part: ChartPartRef | null): void;
    setTextStyle(style: TextStyleAnimationDescriptor | undefined): void;
    /**
     * Draw this view synchronously (export / snapshot), even when it is off
     * screen, then any other pending views.
     */
    flush(): void;
    dispose(): void;
    private unmount;
}
//# sourceMappingURL=view-controller.d.ts.map