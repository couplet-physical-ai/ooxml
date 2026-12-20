/**
 * SmartArt fallback-layout paint decisions: where a node's label sits and how a
 * connector is stroked.
 *
 * `RenderedNode` / `RenderedConnector` carry a set of OPTIONAL paint and
 * placement fields (`fontColor`, `fontWeight`, `fontStyle`, `textX`, `textY`,
 * `textAnchor`, `textBaseline`; `stroke`, `strokeWidth`, `opacity`, `dash`).
 * Every one has a documented binding default, so a renderer that ignored them
 * kept its historic output - which is exactly what four of the five bindings
 * did, hardcoding `fill="white"` and parking circle labels on `cx`/`cy`. Target
 * captions and timeline captions then sat on top of their dot instead of beside
 * or above it.
 *
 * Applying those defaults, and stacking a multi-line label for the three
 * baseline modes, is arithmetic no binding should own a copy of. This module is
 * the single pure decision function: it returns a framework-neutral descriptor
 * and each binding does nothing but map it onto `<text>` / `<tspan>` / `<path>`
 * attributes.
 *
 * @module smartart-node-label
 */
import type { RenderedConnector, RenderedNode } from './smartart-layout-types.js';
import type { SvgTextLine } from './svg-text-lines.js';
/** Label colour when a node carries no `fontColor` override. */
export declare const SMARTART_LABEL_COLOR = "white";
/** Connector stroke colour when the descriptor carries no override. */
export declare const SMARTART_CONNECTOR_STROKE = "#94a3b8";
/** Connector stroke width when the descriptor carries no override. */
export declare const SMARTART_CONNECTOR_WIDTH = 1.5;
/** Connector stroke opacity when the descriptor carries no override. */
export declare const SMARTART_CONNECTOR_OPACITY = 0.5;
/** Resolved paint for one fallback-layout connector path. */
export interface SmartArtConnectorPaint {
    /** SVG path data, copied straight from the descriptor. */
    d: string;
    stroke: string;
    strokeWidth: number;
    opacity: number;
    /** SVG `stroke-dasharray`, or `undefined` for a solid line. */
    dash: string | undefined;
}
/**
 * Resolve a connector's paint, applying the documented default for each field
 * the layout engine left unset.
 */
export declare function smartArtConnectorPaint(connector: RenderedConnector): SmartArtConnectorPaint;
/** Everything a binding needs to draw one node's label, already decided. */
export interface SmartArtNodeLabel {
    /** Whether the node has any label at all; `false` means draw no `<text>`. */
    visible: boolean;
    /** X of the text block (also the x of every `<tspan>`). */
    x: number;
    /** SVG `text-anchor`. */
    textAnchor: 'start' | 'middle' | 'end';
    /** SVG `dominant-baseline` for the block. */
    dominantBaseline: 'auto' | 'hanging' | 'central';
    /** Absolute-positioned lines: one `<tspan>` per entry, at its own `y`. */
    lines: SvgTextLine[];
    fill: string;
    fontSize: number;
    /** SVG `font-weight`, or `undefined` to leave it unset. */
    fontWeight: number | undefined;
    /** SVG `font-style`, or `undefined` to leave it unset. */
    fontStyle: 'italic' | undefined;
}
/**
 * Resolve where and how one fallback-layout node's label is drawn.
 *
 * Circle nodes may park their label away from the centre (`textX` / `textY`
 * with a `textAnchor` and `textBaseline`): target leader captions sit to the
 * right of the ring, timeline captions alternate above and below the axis.
 * Rect and polygon nodes always centre on their own `textX` / `textY`.
 *
 * @param node - A node from `computeSmartArtLayout`.
 * @returns The label descriptor; `visible` is `false` for a text-free node.
 */
export declare function smartArtNodeLabel(node: RenderedNode): SmartArtNodeLabel;
//# sourceMappingURL=smartart-node-label.d.ts.map