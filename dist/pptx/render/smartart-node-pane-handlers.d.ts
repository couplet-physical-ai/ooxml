import type { PptxSmartArtConnection, PptxSmartArtData } from 'ooxml-core/pptx';
/**
 * Pure keyboard / reorder handlers for the SmartArt text pane.
 *
 * This is the single shared implementation ported from what used to be two
 * near-identical per-binding copies (React, Vue). All functions delegate to
 * the core editing ops (which rewire connections and clear drawing shapes)
 * and return either a new {@link PptxSmartArtData} to apply, or `undefined`
 * when the action is a no-op. Keeping this logic out of each binding's panel
 * / composable keeps them thin and makes the behaviour unit-testable once,
 * for every binding.
 *
 * @module smartart-node-pane-handlers
 */
/** Result of a keyboard action: the data to apply plus an optional focus hint. */
export interface NodePaneKeyResult {
    /** Updated SmartArt data to apply via the element patch. */
    data: PptxSmartArtData;
    /**
     * Node id that should receive focus after the update, when known. For a
     * newly inserted sibling this is the sibling that follows `nodeId`.
     */
    focusNodeId?: string;
}
/** Count of top-level nodes (no parentId) in the data model. */
export declare function countTopLevel(data: PptxSmartArtData): number;
/**
 * Enter: insert a sibling node immediately after the current one.
 *
 * Returns the new data and the id of the inserted sibling so the caller can
 * move focus to it.
 */
export declare function addSiblingAfter(data: PptxSmartArtData, nodeId: string): NodePaneKeyResult | undefined;
/**
 * Delete / Backspace on an empty node: remove it (when more than one node
 * remains). Returns the previous sibling / node id to focus when available.
 */
export declare function removeEmptyNode(data: PptxSmartArtData, nodeId: string): NodePaneKeyResult | undefined;
/** Tab: demote a node under its preceding sibling (connection-aware). */
export declare function demote(data: PptxSmartArtData, nodeId: string): PptxSmartArtData | undefined;
/** Shift+Tab: promote a node to its parent's level (connection-aware). */
export declare function promote(data: PptxSmartArtData, nodeId: string): PptxSmartArtData | undefined;
/** Move a node up (-1) or down (+1) within its sibling group. */
export declare function reorder(data: PptxSmartArtData, nodeId: string, direction: 1 | -1): PptxSmartArtData | undefined;
/** Index of a node among its siblings (nodes sharing its parentId). */
export declare function siblingIndex(data: PptxSmartArtData, nodeId: string): number;
/** Number of siblings (including the node itself) sharing its parentId. */
export declare function siblingCount(data: PptxSmartArtData, nodeId: string): number;
/**
 * Connections beyond the editable parent/child tree (e.g. `sibTrans`,
 * `presOf`). Surfaced read-only so the user knows the diagram carries
 * relationships the simple text pane does not edit.
 */
export declare function classifyExtraConnections(data: PptxSmartArtData): PptxSmartArtConnection[];
/** Count of connections beyond the editable parent/child tree. */
export declare function extraConnectionCount(data: PptxSmartArtData): number;
//# sourceMappingURL=smartart-node-pane-handlers.d.ts.map