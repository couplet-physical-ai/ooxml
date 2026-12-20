/**
 * SmartArt layout engine  -  extended family computers (radial, pyramid, venn,
 * funnel, target). Each produces fully-styled `RenderedNode` /
 * `RenderedConnector` view-models from a node array + bounding box.
 *
 * Pure geometry; no framework code. Consolidated from the Vue engine
 * (`packages/vue/src/viewer/composables/smartart-layout.ts`).
 */
import type { PptxSmartArtNode, SmartArtStyle } from 'ooxml-core/pptx';
import type { BoundingBox, SmartArtLayoutResult } from './smartart-layout-types.js';
/** Centre node + satellite nodes arranged radially. */
export declare function computeRadialLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/** Stacked trapezoids forming a pyramid shape (widest at bottom). */
export declare function computePyramidLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/** Overlapping circles arranged radially (≤4 nodes) or horizontally (5+). */
export declare function computeVennLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/** Narrowing trapezoid stages forming a funnel. */
export declare function computeFunnelLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/**
 * Concentric circles (bullseye) with leader lines to labels on the right.
 *
 * Every ring shares the same centre, so the labels cannot sit on it: stacking
 * `n` captions at `(cx, cy)` renders them on top of each other. Each ring's
 * caption is therefore parked in a right-hand column (`textX` / `textY`,
 * `text-anchor: start`) and joined to its ring edge by a leader connector
 * painted in the ring's own colour.
 */
export declare function computeTargetLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
//# sourceMappingURL=smartart-layout-families-extra.d.ts.map