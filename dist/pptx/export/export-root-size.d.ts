/**
 * The size an exported element is rasterised at, and whether its own CSS transform is only a zoom.
 *
 * A slide stage on screen is laid out at the slide's size and zoomed to fit with a uniform
 * `scale` transform. Sizing an export from its on-screen box made the exported resolution follow
 * the window and the zoom, and drew the zoomed stage into the corner of the canvas. A stage is
 * therefore exported at its layout size with that transform dropped (`untransformedRoot`). Any
 * other transform (a rotated or flipped shape exported as a picture) is part of the picture, so
 * such an element keeps its on-screen box and its transform.
 *
 * @module export/export-root-size
 */
/** What {@link measureExportRoot} decided for one element. */
export interface ExportRootSize {
    /** CSS px width to rasterise. */
    width: number;
    /** CSS px height to rasterise. */
    height: number;
    /** Draw the element without its own transform: it is only a zoom. */
    untransformedRoot: boolean;
}
/** The scale of a computed `transform` that only zooms (uniform, positive, unrotated), or undefined. */
export declare function uniformZoomOf(transform: string): number | undefined;
/** See the module comment. */
export declare function measureExportRoot(element: HTMLElement): ExportRootSize;
/** For an `html2canvas` `onclone`: drop the cloned root's zoom, as `untransformedRoot` does. */
export declare function untransformExportClone(clone: HTMLElement): void;
//# sourceMappingURL=export-root-size.d.ts.map