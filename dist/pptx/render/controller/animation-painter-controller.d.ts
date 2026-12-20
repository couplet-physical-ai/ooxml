import { type AnimationPaint } from '../animation-painter.js';
import type { RibbonAnimationEditing } from '../ribbon-animation-editing.js';
type PainterState = {
    mode: 'off';
} | {
    mode: 'once' | 'locked';
    paint: AnimationPaint;
};
export declare function createAnimationPainterController(): {
    getSnapshot: () => PainterState;
    subscribe: (listener: () => void) => () => void;
    cancel: () => void;
    arm(editing: RibbonAnimationEditing | undefined, mode: 'once' | 'locked'): void;
    apply(editing: RibbonAnimationEditing | undefined, elementId: string): void;
};
export {};
//# sourceMappingURL=animation-painter-controller.d.ts.map