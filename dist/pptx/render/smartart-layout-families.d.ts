/**
 * SmartArt layout engine  -  core family computers (list, process, cycle,
 * hierarchy, matrix). Each produces fully-styled `RenderedNode` /
 * `RenderedConnector` view-models from a node array + bounding box.
 *
 * Pure geometry; no framework code. Consolidated from the Vue engine
 * (`packages/vue/src/viewer/composables/smartart-layout.ts`).
 */
import type { PptxSmartArtNode, SmartArtStyle } from 'ooxml-core/pptx';
import type { BoundingBox, SmartArtLayoutResult } from './smartart-layout-types.js';
/** Vertical stacked rounded-rectangles list. */
export declare function computeListLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/** Horizontal chevron/arrow process layout. */
export declare function computeProcessLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/** Circular arrangement of nodes with arc connectors. */
export declare function computeCycleLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/**
 * Tree / org-chart hierarchy with L-shaped connector lines.
 * Falls back to list layout if the tree cannot be built.
 */
export declare function computeHierarchyLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
/** Grid (ceil(sqrt(n)) × rows) layout. */
export declare function computeMatrixLayout(nodes: PptxSmartArtNode[], box: BoundingBox, palette: string[], style: SmartArtStyle, elementId: string): SmartArtLayoutResult;
//# sourceMappingURL=smartart-layout-families.d.ts.map