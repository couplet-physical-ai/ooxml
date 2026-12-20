/**
 * Paint the on-canvas action affordances (see `element-action-affordance`) at a
 * rendered stage boundary, for the bindings that cannot paint them inline.
 *
 * React renders the badge and the tooltip as JSX children of its element
 * container, which wraps EVERY element type. The other four bindings do not
 * wrap: their element renderer dispatches straight to a per-type component
 * (image, chart, table, media, ole, zoom, ...) whose single root IS the element
 * node, so there is no shared parent to hang extra children off. Reproducing
 * the affordance inside all twelve per-type components in each of four bindings
 * would be forty-odd copies of the same markup, which is precisely the drift
 * this change exists to remove.
 *
 * So the four bindings decorate after render instead, exactly as they already
 * do for the role / name / `data-pptx-action` half of the element contract
 * (`applyRenderedElementAccessibility`), and call this alongside it. The pass is
 * idempotent and re-runs on every slide / element-list change, so a framework
 * re-render that discards the nodes simply gets them back.
 *
 * @module render/element-action-affordance-dom
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ActionAffordanceLabels } from './element-action-affordance.js';
/** Where and with what text to paint the affordances. */
export interface ElementActionAffordanceDomOptions {
    /** The live editing canvas is showing these elements. */
    canInteract: boolean;
    /** This stage is a running slide show; suppresses everything. */
    presenting?: boolean;
    labels: ActionAffordanceLabels;
}
/**
 * Paint / refresh / remove the action affordances for every top-level element
 * on `stage`, returning how many elements ended up carrying one.
 *
 * Group CHILDREN are deliberately not decorated: PowerPoint treats a group as
 * one object, the click resolves up to it (`resolveTopLevelElementId`), and
 * React badges only its top-level container. A grouped child's own action is
 * still followed, and still announced, it just does not get its own badge.
 */
export declare function applyElementActionAffordances(stage: ParentNode, elements: readonly PptxElement[], options: ElementActionAffordanceDomOptions): number;
//# sourceMappingURL=element-action-affordance-dom.d.ts.map