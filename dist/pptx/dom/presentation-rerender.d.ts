import type { ElementRenderContext } from './types.js';
/**
 * Re-render the given tracked elements in place against the current playback
 * element states (read by the renderers from `context.presentationStates`).
 *
 * Chart / SmartArt wrappers keep their node identity (only their content is
 * swapped) so a running wrapper CSS animation is not restarted by a per-frame
 * staged-build re-render; other elements (shapes relinquishing static paint for
 * a `p:animClr` colour animation) are replaced wholesale because the wrapper's
 * own box paint changes. Mirrors the reactive per-element re-render the React /
 * Vue bindings get for free from their frameworks.
 */
export declare function reRenderPresentationElements(context: ElementRenderContext, stage: HTMLElement, ids: readonly string[]): void;
//# sourceMappingURL=presentation-rerender.d.ts.map