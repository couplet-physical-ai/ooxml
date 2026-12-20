import type { PptxElement } from 'ooxml-core/pptx';
import type { ElementAnimationState } from './animation-timeline-group.js';
import type { CssStyleMap } from './element-style-transform.js';
/** Text/shape paint targets and the existing picture-frame paint path. */
export declare function getBackgroundAnimationState(element: PptxElement, states: ReadonlyMap<string, ElementAnimationState> | undefined): ElementAnimationState | undefined;
/** Move visual paint off the positioning box so a background target leaves text visible. */
export declare function getBackgroundAnimationLayers<T extends object>(element: PptxElement, style: T, state: ElementAnimationState | undefined): {
    box: T;
    paint: CssStyleMap | undefined;
    targetId: string | undefined;
};
//# sourceMappingURL=background-animation-layers.d.ts.map