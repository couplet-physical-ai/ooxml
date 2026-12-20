/**
 * `animation-sequencer`  -  `AnimationSequencer`, a pure builder that turns a
 * slide's flat `nativeAnimations` list into an ordered {@link AnimationStep}
 * timeline (with cumulative trigger-based delays) plus the `@keyframes` CSS and
 * initial hidden styles. No DOM / framework dependency.
 *
 * @module render/animation-sequencer
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { AnimationStep, AnimationStyle } from './animation-timeline-types.js';
export declare class AnimationSequencer {
    private readonly slide;
    private readonly elementMap;
    private readonly dynamicKeyframeBlocks;
    private readonly pixelateMosaic;
    /**
     * @param pixelateMosaic - Opt-in override for `p:animEffect/@filter="pixelate"`:
     *   `true` plays the blocky mosaic reveal; omitted or `false` (the
     *   default, matching PowerPoint's own behaviour) snaps the element to
     *   its end state. See `resolveFilterEffect`'s doc in
     *   `animation-filter-effects.ts` and `docs/guide/visual-effects.md`.
     */
    constructor(slide: PptxSlide, pixelateMosaic?: boolean);
    /**
     * Returns the CSS properties an element should have before any animations
     * play. Entrance animations start hidden; others are unchanged.
     */
    getInitialStyles(elementId: string): AnimationStyle;
    /**
     * Builds an ordered timeline of animation steps from the slide's
     * `nativeAnimations` array. Steps are ordered as they appear in the
     * OOXML sequence, with computed cumulative delays derived from trigger
     * types.
     */
    buildTimeline(): AnimationStep[];
    /**
     * Returns a `<style>` block string containing all `@keyframes` definitions
     * required by the animations on this slide. Safe to inject into a
     * `<style>` element or `dangerouslySetInnerHTML`.
     */
    getKeyframeDefinitions(): string;
}
//# sourceMappingURL=animation-sequencer.d.ts.map