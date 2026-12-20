import type { AnimationEditingSlide } from '../ribbon-animation-editing.js';
import { type RibbonAnimationsViewState } from '../ribbon-animations-state.js';
interface AnimationPaneRow {
    nodeId: number;
    clickOrder: number | undefined;
    label: string;
}
interface AnimationPaneSnapshot {
    nodeId?: number | undefined;
    context?: RibbonAnimationsViewState | undefined;
    nativeAnimations?: AnimationEditingSlide['nativeAnimations'];
    rows: readonly AnimationPaneRow[];
}
/** Selection shared by the Animation Pane and the Animations ribbon. */
export declare function createAnimationPaneController(): {
    getSnapshot: () => AnimationPaneSnapshot;
    subscribe: (listener: () => void) => () => void;
    sync(context: RibbonAnimationsViewState): void;
    select(nodeId: number | undefined): void;
};
export {};
//# sourceMappingURL=animation-pane-controller.d.ts.map