/**
 * `diagram-drawing-shape-reveal`: staged reveal projection for the
 * PRE-COMPUTED `dsp:` drawing shapes a SmartArt element caches
 * (`smartArtData.drawingShapes`), as opposed to `diagram-build.ts`'s
 * `resolveRevealedSmartArtNodes`, which projects the NODE tree consumed by
 * the shared layout-engine fallback path.
 *
 * Every binding's SmartArt renderer prefers the cached drawing when present
 * (it is PowerPoint's own layout output), so a staged `p:bldDgm` build must
 * reveal it too. Two reveal strategies, exactly mirroring `diagram-build.ts`:
 *
 *  - **Authored-index** (`resolveRevealedDrawingShapes` given a
 *    `DiagramRevealDescriptor`): each shape is mapped back to its source node
 *    id via `resolveDrawingShapeNodeId` and kept only when that node id is in
 *    the revealed set; a shape that cannot be mapped to any node (background /
 *    connector decoration) is always kept, since it carries no node identity
 *    of its own to gate on. This is exact, but only as exact as
 *    `resolveDrawingShapeNodeId`'s best-effort mapping is.
 *  - **Count-based fallback** (no descriptor, only `state.build`): the shape
 *    list has no per-node identity to filter by, so it is trimmed to a
 *    proportional PREFIX (`shownNodeCount / totalNodes` of the shape count),
 *    same as every binding computed inline before this module existed.
 *
 * @module render/diagram-drawing-shape-reveal
 */
import type { PptxSmartArtDrawingShape, PptxSmartArtNode } from 'ooxml-core/pptx';
import type { ElementAnimationState } from './animation-timeline-types.js';
/**
 * Resolve the cached drawing shapes revealed at the current playback state,
 * preferring the authored-index {@link DiagramRevealDescriptor}
 * (`state.diagramReveal`) over the count-based `state.build` when both are
 * available, and revealing every shape when neither applies. Every binding's
 * SmartArt element renderer calls this in place of hand-rolling the
 * proportional-count slice.
 */
export declare function resolveRevealedDrawingShapes(shapes: readonly PptxSmartArtDrawingShape[], nodes: readonly PptxSmartArtNode[], state: Pick<ElementAnimationState, 'build' | 'diagramReveal'> | undefined): PptxSmartArtDrawingShape[];
/**
 * Node id for each REVEALED drawing shape, index-aligned with `revealed`.
 *
 * The ids are resolved over the FULL cached shape list, never over the
 * revealed subset: `resolveDrawingShapeNodeId` maps by position whenever the
 * shape count equals the node count, and a partially revealed subset breaks
 * that alignment (with one node shown, the first rendered shape is whichever
 * node the authored reveal named, not the first node). Resolving over the
 * full list, then picking ids by shape identity (the reveal filters the same
 * objects, see {@link resolveRevealedDrawingShapes}), keeps the tag correct
 * for every reveal state. Every binding stamps its `data-smartart-node-id`
 * (and looks up its a11y label) through this.
 */
export declare function resolveRevealedDrawingShapeNodeIds(allShapes: readonly PptxSmartArtDrawingShape[], revealed: readonly PptxSmartArtDrawingShape[], nodes: readonly PptxSmartArtNode[]): (string | undefined)[];
//# sourceMappingURL=diagram-drawing-shape-reveal.d.ts.map