/**
 * Shared styling for the AI change overlay: the keyframes/glow CSS injected once
 * per binding, and a pure per-change ghost-rect style builder so React / Vue /
 * Angular / Svelte / Vanilla all animate an edit identically. The overlay is a
 * layer INSIDE the already-scaled slide stage, so bounds are used verbatim (in
 * slide CSS pixels). A ghost has two phases: `start` (pre-flip) and `end`
 * (post-flip); toggling from start to end on the next frame drives the CSS
 * transition (glide old->new, fade/scale in-out). The glow-pulse rides on top.
 */
import type { ResolvedAiChangeAnimationConfig } from './change-animator.js';
import type { AiElementChange } from './change-diff.js';
/** Data attribute a binding stamps on a real element node to glow it. */
export declare const AI_CHANGE_ATTR = "data-pptx-ai-changed";
/** Keyframes + the real-element glow rule, parameterised by the resolved config. */
export declare function aiChangeAnimationCss(config: ResolvedAiChangeAnimationConfig): string;
/** A plain style object usable as React inline style / Vue :style / etc. */
export interface GhostStyle {
    position: 'absolute';
    left: number;
    top: number;
    width: number;
    height: number;
    opacity: number;
    transform: string;
    transition: string;
    boxShadow: string;
    border: string;
    borderRadius: string;
    pointerEvents: 'none';
    zIndex: number;
}
/**
 * Compute the ghost rectangle style for one change at a given phase. `start` is
 * the pre-flip state, `end` the post-flip state a binding sets on the next frame
 * so the browser transitions between them.
 */
export declare function changeGhostStyle(change: AiElementChange, phase: 'start' | 'end', config: ResolvedAiChangeAnimationConfig): GhostStyle;
//# sourceMappingURL=change-animation-css.d.ts.map