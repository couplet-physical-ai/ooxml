import type { RibbonAnimationsViewState } from '../render/index.js';
import type { RibbonAnimationTimingEdit } from '../render/ribbon-animation-editing.js';
export declare function createAnimationsTimingView(doc: Document, request: (edit: RibbonAnimationTimingEdit) => void): {
    el: HTMLDivElement;
    sync: (state: RibbonAnimationsViewState) => void;
};
//# sourceMappingURL=ribbon-animations-timing-view.d.ts.map