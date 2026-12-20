/**
 * The Ribbon Animations tab's "Preview" command: a real in-place preview of
 * the selected element's authored effect, played directly on the live canvas
 * node.
 *
 * Only Svelte and Vanilla ever wired this up for real: React and Vue's
 * Preview button just highlighted itself for a second and did nothing, and
 * Angular's started the FULL slide show, leaving the editor entirely. Vanilla
 * already shared one copy of this DOM player between its own ribbon and
 * inspector-panel Preview buttons ("Shared by the ribbon's Preview command
 * and the inspector panel's Preview button so the two surfaces can never
 * drift apart" - the same reasoning now applies across bindings, not just
 * within one). This module is that one implementation, lifted out so all five
 * ribbons can call it instead of five (or fewer) independent re-implementations.
 *
 * The scope is deliberately the same as the two bindings that already worked:
 * a one-shot preview of the SELECTED element's own effect (the button is
 * disabled otherwise), not a full click-stepped playback of the slide's whole
 * animation sequence - that is what presentation mode's
 * `PresentationAnimationController` already does, and reusing this simpler
 * player is what kept the fix bounded enough to land in all five bindings at
 * once instead of none.
 *
 * @module render/animation-ribbon-preview
 */
import type { PptxElementAnimation } from 'ooxml-core/pptx';
import type { AnimationPreviewDescriptor } from './animation-preview.js';
/**
 * Build the preview descriptor for one animation entry.
 *
 * The motion path wins over the preset buckets: a path is the effect being
 * authored on the canvas at that moment, and playing a fade instead would
 * hide the travel entirely (which is the only thing the author is looking
 * at).
 *
 * @param target - The rendered node, used only to measure the slide stage:
 * path coordinates are fractions of the SLIDE, not of the element box.
 */
export declare function buildAnimationRibbonPreview(animation: PptxElementAnimation, target: HTMLElement): AnimationPreviewDescriptor | undefined;
/**
 * Play a one-shot canvas preview of `animation`'s effect by injecting the
 * shared keyframes and applying the CSS animation shorthand to the element's
 * own rendered node (found by `data-element-id`). A no-op when the element is
 * not mounted (e.g. it is on a different slide) or the animation has no
 * effect to show.
 */
export declare function playAnimationRibbonPreview(doc: Document, animation: PptxElementAnimation | undefined): void;
//# sourceMappingURL=animation-ribbon-preview.d.ts.map