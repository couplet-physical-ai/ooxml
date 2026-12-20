import type { PptxElement } from 'ooxml-core/pptx';
import type { ChartPartRef, PptxThreeViewElement, Rendering3DFlags, TextStyleAnimationDescriptor, ThreeViewSpec } from '../../index.js';
import type { ElementRenderContext } from '../types.js';
/**
 * three-view: the Vanilla binding's glue for `<pptx-three-view>`, the shared
 * custom element that hosts every three.js scene (3D chart, 3D SmartArt)
 * through one WebGL context (see `packages/shared/src/three-view/`).
 *
 * A renderer builds its normal SVG wrapper first, then
 * {@link mountThreeViewInto} moves that wrapper's content into a new
 * `<pptx-three-view>` as the element's slotted 2D fallback (shown while the
 * scene loads, and kept when `three` is missing or the scene fails). The
 * element owns the lazy `three` load, sizing, visibility and disposal, so
 * nothing here needs a MutationObserver or a handle registry.
 *
 * @module three-view
 */
/** The six resolved flags, read off the render context. */
export declare function rendering3DFlagsOf(context: ElementRenderContext): Rendering3DFlags;
export interface ThreeViewMountOptions {
    spec: ThreeViewSpec;
    interactive: boolean;
    selectedPart?: ChartPartRef | null;
    textStyle?: TextStyleAnimationDescriptor;
}
/**
 * Move `wrapper`'s children into a `<pptx-three-view>` (their fallback slot)
 * and append the view to `wrapper`. Returns the view: the outgoing stage's
 * live view for the same spec when a stage rebuild offers one (see
 * `three-view-reuse.ts`), else a new one.
 */
export declare function mountThreeViewInto(doc: Document, wrapper: HTMLElement | SVGElement, options: ThreeViewMountOptions): PptxThreeViewElement;
/**
 * Whether a chart's 3D marks are selectable/draggable here: the SAME gate
 * `chart-editable.ts` applies to the flat 2D marks (authoring canvas, editing
 * wired up, drilldown not locked by `noDrilldown`, and the chart itself
 * selected, so a first click on an unselected chart selects the element).
 */
export declare function isChart3DEditable(element: PptxElement, context: ElementRenderContext): boolean;
/** The persisted chart-part selection when it belongs to `element`. */
export declare function selectedChartPartOf(element: PptxElement, context: ElementRenderContext): ChartPartRef | null;
/**
 * Route a chart view's select/drag events onto the SAME
 * `context.onChartPartSelect` / `context.onChartPointChange` path the flat 2D
 * chart's on-canvas editing uses, through the shared `applyChart3DSelect` /
 * `applyChart3DDrag`, and show the mid-drag value badge the 2D drag shows.
 */
export declare function wireChartThreeViewEvents(view: PptxThreeViewElement, element: PptxElement, context: ElementRenderContext, badgeHost: HTMLElement | SVGElement): void;
/**
 * Forward an animation text-style descriptor to every `<pptx-three-view>`
 * under `el`: its canvas-drawn labels/captions are out of reach of the CSS
 * override the rest of the element gets.
 */
export declare function applyThreeViewTextStyle(el: ParentNode, style: TextStyleAnimationDescriptor | undefined): void;
//# sourceMappingURL=three-view.d.ts.map