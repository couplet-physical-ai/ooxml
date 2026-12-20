import type { SmartArtLayoutResult, SmartArtNodeA11y } from '../../index.js';
/**
 * SVG assembly for the SmartArt fallback path (no pre-computed drawing
 * shapes): renders the geometry produced by the shared layout engine
 * (`computeSmartArtLayout`), mirroring the fallback `<svg>` branch of every
 * other binding (connectors behind nodes, rect / circle / polygon nodes with
 * multi-line labels).
 *
 * Label placement / colour and connector paint are decided by the shared
 * `smartArtNodeLabel` / `smartArtConnectorPaint`, so the optional descriptor
 * fields (target leader captions, gear legend rows, timeline captions above and
 * below the axis, per-node font colour / weight / style, coloured stems) are
 * honoured here exactly as they are in React.
 */
/** Build the fallback layout `<svg>` for a computed SmartArt layout. */
export declare function buildSmartArtFallbackSvg(doc: Document, layout: SmartArtLayoutResult, a11yNodes?: readonly SmartArtNodeA11y[], nodeIds?: readonly string[]): SVGSVGElement;
//# sourceMappingURL=smartart-fallback.d.ts.map