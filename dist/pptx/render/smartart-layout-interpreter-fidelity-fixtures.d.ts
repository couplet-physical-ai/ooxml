/**
 * Fidelity corpus - representative DiagramML layout definitions + data nodes.
 *
 * Each builder authors a faithful `dgm:layoutDef` fragment as an `XmlObject`
 * (the same shape fast-xml-parser emits for a real Office built-in) and runs it
 * through the production `parseSmartArtLayoutDefinition` parser, so the fidelity
 * tests exercise the interpreter against the *real parse path* rather than
 * hand-built typed objects. Attribute values are strings, exactly as they arrive
 * from XML. Pure data; no framework code, no DOM.
 */
import type { PptxSmartArtLayoutDefinition, PptxSmartArtNode, XmlObject } from 'ooxml-core/pptx';
import type { RenderedCircleNode, RenderedNode, RenderedPolygonNode, RenderedRectNode } from './smartart-layout-types.js';
export declare const PALETTE: string[];
export declare const BOX: {
    readonly width: 400;
    readonly height: 300;
};
export declare const STYLE: 'flat';
export declare const ID = "fx1";
/** Parse a DiagramML CT_DiagramDefinition XmlObject into the typed model. */
export declare function parseDef(xml: XmlObject): PptxSmartArtLayoutDefinition;
/** Basic Process (`lin`, left-to-right) with a sibSp gap + item aspect. */
export declare function linearDef(): PptxSmartArtLayoutDefinition;
/** Vertical list (`lin`, top-to-bottom) - stacks the points in a column. */
export declare function verticalListDef(): PptxSmartArtLayoutDefinition;
/** Basic Cycle (`cycle`, full 360 span from the top). */
export declare function cycleDef(): PptxSmartArtLayoutDefinition;
/** Half-cycle (`cycle`, 180 span) - an open arc. */
export declare function halfCycleDef(): PptxSmartArtLayoutDefinition;
/** Basic Pyramid (`pyra`) with a small band gap. */
export declare function pyramidDef(): PptxSmartArtLayoutDefinition;
/** Snake / basic-block-list (`snake`) - wraps points into a grid. */
export declare function snakeDef(): PptxSmartArtLayoutDefinition;
/** Organisation Chart (`hierRoot` + `hierChild`). */
export declare function hierarchyDef(): PptxSmartArtLayoutDefinition;
/** Composite (`composite`) - two side-by-side half-width slots. */
export declare function compositeDef(): PptxSmartArtLayoutDefinition;
/**
 * Connector process (`conn`) - flow points joined by drawn connectors.
 *
 * The root arranger is `conn` so the interpreter declines (returns `undefined`)
 * until a sibling agent teaches `discoverArrangement` the `conn` family; at that
 * point the gated fidelity assertions in the integration suite activate.
 */
export declare function connDef(): PptxSmartArtLayoutDefinition;
/** `count` flat content nodes with ids "1".."count". */
export declare function contentNodes(count: number): PptxSmartArtNode[];
/** One root with `count - 1` children (a single-level org tree of `count` nodes). */
export declare function oneLevelTree(count: number): PptxSmartArtNode[];
export declare const rectsOf: (nodes: readonly RenderedNode[]) => RenderedRectNode[];
export declare const circlesOf: (nodes: readonly RenderedNode[]) => RenderedCircleNode[];
export declare const polygonsOf: (nodes: readonly RenderedNode[]) => RenderedPolygonNode[];
//# sourceMappingURL=smartart-layout-interpreter-fidelity-fixtures.d.ts.map