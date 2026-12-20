/**
 * smartart-accessibility.ts: framework-agnostic accessibility metadata for the
 * SmartArt renderer, shared across the React, Vue, and Angular bindings.
 *
 * The generated SmartArt SVG is otherwise opaque to assistive technology. These
 * pure helpers derive a screen-reader description of the whole diagram, a label
 * for each node, and a small `SmartArtA11y` view-model that a binding maps onto
 * `role="img"` + `aria-label` on the container and a `<title>` / `aria-label`
 * per node. No DOM, no framework imports.
 */
import type { PptxSmartArtData, SmartArtLayoutType } from 'ooxml-core/pptx';
/** Resolve a SmartArt diagram's layout family to a friendly label. */
export declare function smartArtLayoutLabel(type: SmartArtLayoutType | undefined): string;
/**
 * Build a concise screen-reader description of an entire SmartArt diagram, e.g.
 * `"Hierarchy SmartArt diagram with 5 nodes: CEO; VP Marketing; ..."`.
 *
 * Node texts are listed up to {@link MAX_LISTED_NODES}; the remainder is
 * summarised as `"and N more"`. An empty diagram yields a node-free sentence.
 */
export declare function describeSmartArtDiagram(data: PptxSmartArtData): string;
/**
 * Build the ARIA label for a single SmartArt node, e.g.
 * `"Node 2 of 5: VP Marketing"`. `index` is zero-based; `total` is the node
 * count. An empty node text yields `"Node 2 of 5"` (no trailing colon).
 */
export declare function smartArtNodeAriaLabel(text: string, index: number, total: number): string;
/** Accessibility view-model for one SmartArt node. */
export interface SmartArtNodeA11y {
    /** Stable node id (for keying). */
    id: string;
    /** `aria-label` / `<title>` text for the node. */
    label: string;
}
/**
 * Accessibility view-model for a whole SmartArt diagram. A binding maps this
 * onto `role="img"` + `aria-label` on the container and a per-node label.
 */
export interface SmartArtA11y {
    /** ARIA role for the container element. Always `"img"`. */
    role: 'img';
    /** Container `aria-label` (the full diagram description). */
    label: string;
    /** Per-node labels in flattened, depth-first order. */
    nodes: SmartArtNodeA11y[];
}
/**
 * Build the complete {@link SmartArtA11y} view-model for a diagram: the
 * container description plus a per-node label for every content node.
 */
export declare function buildSmartArtA11y(data: PptxSmartArtData): SmartArtA11y;
//# sourceMappingURL=smartart-accessibility.d.ts.map