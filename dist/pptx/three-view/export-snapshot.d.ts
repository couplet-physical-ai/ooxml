/** Longest {@link settleThreeViews} waits for a view still loading, in ms. */
export declare const THREE_VIEW_SETTLE_TIMEOUT_MS = 4000;
/** Attribute marking the `<img>` a snapshot left in a clone. */
export declare const THREE_VIEW_SNAPSHOT_ATTR = "data-three-view-snapshot";
/**
 * Resolve once every `<pptx-three-view>` under `root` has finished loading
 * (ready, unavailable, error, or no spec), or after `timeoutMs`. Then draws
 * each ready view once so its canvas holds a current frame.
 */
export declare function settleThreeViews(root: ParentNode, timeoutMs?: number): Promise<void>;
/**
 * Replace every `<pptx-three-view>` in `cloneRoot` with the live view's
 * current pixels plus a copy of its DOM overlay. `originalRoot` is the live
 * tree `cloneRoot` was cloned from; views are paired in document order, so
 * call this BEFORE anything removes nodes from the clone. Views that are not
 * ready are left alone (their slotted 2D fallback is what gets captured).
 *
 * Serves both raster paths: the `foreignObject` path passes its own
 * `cloneNode(true)` copy, and html2canvas passes the element it cloned into
 * its capture iframe (see `export/html2canvas-clone.ts`).
 */
export declare function snapshotThreeViewsIntoClone(originalRoot: ParentNode, cloneRoot: ParentNode): void;
//# sourceMappingURL=export-snapshot.d.ts.map