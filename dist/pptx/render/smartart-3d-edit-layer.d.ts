/**
 * The inline-editing layer over a 3D SmartArt view (framework-agnostic).
 *
 * `<pptx-three-view>` keeps a SmartArt's 2D SVG only as its fallback, hidden
 * once the scene is up, so a binding that edits node text on the canvas lays
 * a second render of the diagram over the scene with its SVG paint hidden:
 * its `[data-smartart-node-id]` groups still take the double-click and the
 * textarea it opens is not SVG, so it shows. That layer is an input surface,
 * not a second copy of the element, so its element markers go.
 *
 * @module smartart-3d-edit-layer
 */
/** Element markers a second render of a diagram must not repeat. */
export declare const EDIT_LAYER_MARKER_ATTRS: readonly ['data-element-id', 'data-testid', 'data-pptx-element', 'role', 'aria-label', 'aria-roledescription'];
/** Remove the element markers from `root` and everything under it, except on its controls. */
export declare function stripEditLayerMarkers(root: Element): void;
/**
 * The `[data-smartart-node-id]` element under viewport point `(x, y)` inside
 * `root`, by geometry: the smallest node containing the point. Unlike
 * `document.elementsFromPoint`, this finds nodes that hit-testing skips, such
 * as a hidden layer's `pointer-events: none` groups.
 *
 * A node is tested against its drawn shapes where the host can, so a rotated
 * diagram resolves the node under the pointer rather than a neighbour whose
 * bounding box merely overlaps it; otherwise by its bounding box.
 */
export declare function smartArtNodeAtPoint(root: ParentNode, x: number, y: number): Element | null;
/** Marks an edit layer whose node hover {@link routeEditLayerPointerToNodes} routes. */
export declare const SMARTART_3D_EDIT_LAYER_ATTRIBUTE = "data-smartart-3d-edit-layer";
/**
 * Whether `event` is one {@link routeEditLayerPointerToNodes} forwarded to a node. Inside a
 * routed layer only these say which node the pointer is over: the browser's own `mouseover` /
 * `mouseout` of a node group fire as the pointer crosses the group's painted parts (its label),
 * while the pointer stays over the node's fill, so a handler acting on them hides the fill
 * swatches the moment the pointer leaves the label.
 */
export declare function isForwardedEditLayerEvent(event: Event): boolean;
/**
 * Route a 3D edit layer's pointer input to the node under the pointer, found by
 * geometry (`smartArtNodeAtPoint`) instead of by event target.
 *
 * The layer is an invisible copy under a perspective scene, and a node group is
 * only hit where it paints (often its label alone), so a double-click or hover
 * on the node's fill missed the group's own handlers. This forwards a
 * double-click as `dblclick` and a change of hovered node as enter / leave events
 * (`mouseover`, `mouseenter`, `mouseout`, `mouseleave`) to the group, so each binding's existing editor and fill swatches run unchanged.
 * Returns a function that removes the listeners.
 */
export declare function routeEditLayerPointerToNodes(layer: Element): () => void;
//# sourceMappingURL=smartart-3d-edit-layer.d.ts.map