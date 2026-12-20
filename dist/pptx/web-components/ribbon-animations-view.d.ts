import type { RibbonAnimationsIntent, RibbonAnimationsViewState } from '../render/index.js';
import type { RibbonAnimationTimingEdit } from '../render/ribbon-animation-editing.js';
/** All Animations markup lives here. The host only reflects state and routes native intents. */
export declare function createRibbonAnimationsView(doc: Document, actions: {
    request: (intent: RibbonAnimationsIntent) => void;
    editTiming: (edit: RibbonAnimationTimingEdit) => void;
    armPainter: (mode: 'once' | 'locked') => void;
}): {
    groups: HTMLElement[];
    sync: (state: RibbonAnimationsViewState, painterActive: boolean, canPaint: boolean) => void;
};
//# sourceMappingURL=ribbon-animations-view.d.ts.map