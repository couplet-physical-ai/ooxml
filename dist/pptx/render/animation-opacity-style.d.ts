import type { ElementAnimationState } from './animation-timeline-group.js';
/** The active fixed value replaces authored opacity and leaves CSS ramps independent. */
export declare function getAnimationOpacity(state: ElementAnimationState | undefined, authored: number | string | undefined): number | string | undefined;
/** Apply/restore a fixed opacity without erasing an element's authored alpha. */
export declare function applyAnimationOpacity(element: HTMLElement, state: ElementAnimationState | undefined): void;
//# sourceMappingURL=animation-opacity-style.d.ts.map