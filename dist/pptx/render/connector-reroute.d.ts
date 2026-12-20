/**
 * Connector dynamic rerouting: recalculates connector endpoints when
 * connected shapes are moved or resized. Pure (no framework imports).
 *
 * Connectors reference shapes via `shapeStyle.connectorStartConnection` and
 * `shapeStyle.connectorEndConnection`, each containing a `shapeId` and a
 * `connectionSiteIndex`. When the referenced shape moves or resizes, the
 * connector's position and dimensions must be updated to follow.
 */
import type { PptxElement } from 'ooxml-core/pptx';
export { getConnectionSites, getShapeConnectionSites, getUnrotatedShapeConnectionSites, transformConnectionSite, } from './connector-sites.js';
export type { ConnectionSite, ConnectionSiteFrame } from './connector-sites.js';
/** Describes the updated geometry for a connector after rerouting. */
export interface ReroutedConnector {
    /** The connector element ID. */
    id: string;
    /** New x position. */
    x: number;
    /** New y position. */
    y: number;
    /** New width. */
    width: number;
    /** New height. */
    height: number;
    /**
     * Recomputed horizontal flip flag. True when the resolved end point is to
     * the left of the start point, matching how `getConnectorPathGeometry`
     * derives the start/end corners (and thus arrowhead direction) from the
     * flip flags. Omitted only when produced outside {@link computeConnectorGeometry}.
     */
    flipHorizontal?: boolean;
    /** Recomputed vertical flip flag. True when the end point is above the start. */
    flipVertical?: boolean;
}
/** A connection reference (shape + site index) on a connector endpoint. */
export interface ConnectorConnectionRef {
    shapeId?: string;
    connectionSiteIndex?: number;
}
/**
 * Index the slide's elements by every id a connector may reference them with.
 *
 * `a:stCxn/@id` is the OOXML `p:cNvPr/@id` of the target shape ("2"), which the
 * parser keeps on the element as `shapeId`; the element's own `id` is a
 * synthetic part-scoped key ("ppt/slides/slide1.xml-shape-0"). A connector the
 * USER draws in the viewer instead stores the model id, because that is what
 * the canvas has in hand. Both spellings therefore occur in one deck, and a
 * lookup that honoured only the model id silently skipped every connector that
 * came out of a real `.pptx` - which is why "connectors follow their shape"
 * looked implemented while never firing on an authored deck.
 *
 * Model ids are written last so they win any collision with a raw id.
 */
export declare function buildConnectorElementLookup(elements: PptxElement[]): Map<string, PptxElement>;
/**
 * Find all connectors on the slide that reference any of the given element IDs
 * via `connectorStartConnection`/`connectorEndConnection`, and recalculate
 * their positions based on the current shape positions.
 *
 * @param elements - All elements on the current slide (after moves applied).
 * @param movedElementIds - Set of element IDs that were moved or resized.
 * @returns Array of rerouted connector descriptors with updated geometry.
 */
export declare function rerouteConnectorsForMovedElements(elements: PptxElement[], movedElementIds: Set<string>): ReroutedConnector[];
/**
 * Compute the new geometry for a single connector given its connection
 * references and the current element positions. Returns null if a referenced
 * shape cannot be found.
 */
export declare function computeConnectorGeometry(connector: PptxElement, startConn: ConnectorConnectionRef | undefined, endConn: ConnectorConnectionRef | undefined, elementMap: Map<string, PptxElement>): ReroutedConnector | null;
/**
 * Apply rerouted connector positions to a slide's element array.
 * Returns a new array with updated connector positions (or the same reference
 * when there is nothing to apply).
 */
export declare function applyReroutedConnectors(elements: PptxElement[], rerouted: ReroutedConnector[]): PptxElement[];
//# sourceMappingURL=connector-reroute.d.ts.map