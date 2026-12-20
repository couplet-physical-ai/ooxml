/**
 * Framework-agnostic helpers for inline (on-canvas) SmartArt node text editing.
 *
 * The actual text mutation lives in `ooxml-core/pptx`
 * (`updateSmartArtNodeText`); these helpers cover the pure, binding-independent
 * concerns around it:
 *
 * - `findSmartArtNodeText`: look up a node's current text by id.
 * - `shouldCommitSmartArtNodeText`: decide whether a new value differs from the
 *   current one (so a no-op blur does not push a history entry).
 * - `measureSvgViewportRect`: measure SVG geometry in local coordinates so an
 *   HTML overlay inherits the diagram's outer transform exactly once.
 *
 * @module smartart-inline-edit
 */
import type { PptxSmartArtData, PptxSmartArtDrawingShape, PptxSmartArtNode } from 'ooxml-core/pptx';
/** Offer each fill choice once, even when the diagram cycles a single colour across its nodes. */
export declare function smartArtNodeSwatches(palette: readonly string[]): string[];
/** A minimal rectangle (DOMRect-compatible) used for overlay positioning. */
export interface InlineEditRect {
    left: number;
    top: number;
    width: number;
    height: number;
}
/**
 * Return the current text of the SmartArt node with the given id, or
 * `undefined` when no such node exists.
 */
export declare function findSmartArtNodeText(data: PptxSmartArtData, nodeId: string): string | undefined;
/**
 * Whether committing `nextText` to `nodeId` is a real change.
 *
 * Returns `false` when the node is missing or the text is identical, allowing
 * callers to skip a redundant update + history entry on blur / Enter.
 */
export declare function shouldCommitSmartArtNodeText(data: PptxSmartArtData, nodeId: string, nextText: string): boolean;
/**
 * Resolve which SmartArt model node a pre-computed drawing shape represents, so
 * a clicked drawing shape can be edited inline.
 *
 * Drawing shapes do not carry the model node id directly, so this applies a
 * cascade of progressively weaker heuristics:
 *
 * 1. Reflow-generated shapes embed the node id in their `id`
 *    (`reflow-<layout>-<nodeId>`); match the suffix against a known node id.
 * 2. When the shape count equals the node count, map by position (the common
 *    1:1 document-order case).
 * 3. Fall back to a unique, non-empty text match.
 *
 * Returns the resolved node id, or `undefined` when no confident match exists
 * (in which case the shape is not made editable).
 *
 * Arrow/connector shapes (preset geometry names that end with `"Arrow"`, e.g.
 * `rightArrow`, `leftRightArrow`, `downArrow`) that carry no text are always
 * structural decorators in SmartArt - never editable node content. They are
 * excluded before any heuristic runs so that reflow connector shapes with ids
 * like `reflow-bending-arrow-n1` (which end with `-n1` and would otherwise
 * match node `n1` via heuristic 1) are correctly left untagged.
 *
 * Arrow shapes that DO carry text (e.g. content nodes in an "Opposing Arrows"
 * layout) are intentional content and are allowed through.
 */
export declare function resolveDrawingShapeNodeId(shape: PptxSmartArtDrawingShape, shapeIndex: number, shapes: readonly PptxSmartArtDrawingShape[], nodes: readonly PptxSmartArtNode[]): string | undefined;
/**
 * Subtract a container origin from a node rectangle in the same coordinate space.
 *
 * Both rectangles must already use the overlay's local coordinate space.
 * Screen rectangles are unsuitable when the overlay inherits a transform;
 * use `measureSvgViewportRect` for the SVG-backed SmartArt overlays.
 */
export declare function computeInlineEditorRect(nodeRect: InlineEditRect, containerRect: InlineEditRect): InlineEditRect;
/**
 * Measure an SVG graphic in its outermost SVG viewport's local CSS pixels.
 *
 * The viewport and the HTML overlay must share an origin. This accounts for
 * SVG viewBox/letterboxing and internal transforms, but deliberately excludes
 * outer HTML transforms that the overlay will inherit itself.
 */
export declare function measureSvgViewportRect(source: Element): InlineEditRect | null;
/**
 * Project a zero-origin SVG viewBox rectangle into an untransformed CSS viewport
 * using `xMidYMid meet`. The editor and SVG can then inherit the same outer
 * zoom, rotation and flip without applying those transforms twice.
 */
export declare function projectSmartArtViewBoxRect(nodeRect: InlineEditRect, viewBox: {
    width: number;
    height: number;
}, viewport: {
    width: number;
    height: number;
}): InlineEditRect | null;
//# sourceMappingURL=smartart-inline-edit.d.ts.map