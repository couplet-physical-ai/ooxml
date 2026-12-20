/**
 * `connector-endpoints`: attaching and detaching a connector's ends on canvas.
 *
 * `connector-reroute` keeps a BOUND connector following its shapes and
 * `connector-authoring` turns a site-to-site drag into a new connector. Neither
 * lets the user change an existing connector's bindings, which is what
 * PowerPoint's two endpoint handles do: drag one onto a shape and it gains an
 * `a:stCxn` / `a:endCxn` and starts following that shape; drag it onto empty
 * canvas and the binding is removed and the end stays where it is dropped.
 *
 * That was implemented in no binding at all. React shipped a `ConnectorOverlay`
 * for the site-to-site creation gesture, but nothing ever passed the
 * `connectorCreationMode` / `onCreateConnector` props that mount it, so the
 * whole path was unreachable; the other four had no overlay in the first place.
 *
 * Everything here is slide-pixel space and free of framework imports: a binding
 * supplies pointer positions already converted out of screen space, and applies
 * the returned descriptor.
 *
 * @module render/connector-endpoints
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ConnectorConnectionRef } from './connector-reroute.js';
/** Which end of a connector a gesture is moving. */
export type ConnectorEndpointKind = 'start' | 'end';
/** One draggable endpoint of a selected connector, in slide px. */
export interface ConnectorEndpointHandle {
    kind: ConnectorEndpointKind;
    x: number;
    y: number;
    /** True when the end carries an `a:stCxn` / `a:endCxn` binding. */
    attached: boolean;
}
/** A connection site a dragged endpoint can be dropped onto, in slide px. */
export interface ConnectorSiteCandidate {
    /** The target element's model id (what a canvas has in hand). */
    elementId: string;
    /** The id the binding must reference: `p:cNvPr/@id` when the deck has one. */
    shapeId: string;
    siteIndex: number;
    x: number;
    y: number;
}
/** Default snap radius in slide px, matching the site dot's own hit area. */
export declare const CONNECTOR_SITE_SNAP_PX = 14;
/**
 * The two endpoints of `connector`, in slide px.
 *
 * The flip flags decide which corner of the bounding box each end sits on:
 * `getConnectorPathGeometry` derives the line's direction from them, so a
 * connector drawn right-to-left has its START at `x + width`. Reading the
 * corners any other way puts the handles on the wrong ends and an endpoint drag
 * silently reverses the arrowhead.
 */
export declare function getConnectorEndpointHandles(connector: PptxElement): ConnectorEndpointHandle[];
/**
 * Every connection site on the slide a connector end could bind to.
 *
 * Resolved through `getShapeConnectionSites`, the SAME list the reroute reads,
 * so a site dot is drawn exactly where the connector will land. React's overlay
 * used the four-edge-midpoint fallback instead, which meant that on any shape
 * carrying a real `a:cxnLst` the dots were drawn in one place and the connector
 * jumped to another the first time the shape moved.
 */
export declare function collectConnectorSiteCandidates(elements: readonly PptxElement[]): ConnectorSiteCandidate[];
/** The nearest candidate within `radius` slide px of the point, or `null`. */
export declare function findConnectorSiteNear(candidates: readonly ConnectorSiteCandidate[], x: number, y: number, radius?: number): ConnectorSiteCandidate | null;
/** The geometry + bindings a connector takes after one of its ends is moved. */
export interface ConnectorEndpointUpdate {
    x: number;
    y: number;
    width: number;
    height: number;
    flipHorizontal: boolean;
    flipVertical: boolean;
    /** Null detaches the endpoint; undefined leaves it unchanged. */
    startConnection?: ConnectorConnectionRef | null;
    endConnection?: ConnectorConnectionRef | null;
}
/**
 * The connector that results from dropping `kind` at `point`.
 *
 * `target` is the connection site the drop snapped to, or `null` for a drop on
 * empty canvas, which explicitly detaches that end so a later save removes
 * the native binding.
 */
export declare function resolveConnectorEndpointUpdate(connector: PptxElement, elements: readonly PptxElement[], kind: ConnectorEndpointKind, point: {
    x: number;
    y: number;
}, target: ConnectorSiteCandidate | null): ConnectorEndpointUpdate;
/**
 * `connector` with an endpoint update applied.
 *
 * Shared so a detached endpoint carries its explicit null through the canvas
 * and into the package writer.
 */
export declare function withConnectorEndpointUpdate(connector: PptxElement, update: ConnectorEndpointUpdate): PptxElement;
//# sourceMappingURL=connector-endpoints.d.ts.map