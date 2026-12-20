/** Explicit editor-only DOM is omitted by both raster export strategies. */
export declare function isExportIgnoredElement(element: Element): boolean;
/**
 * Prepare a detached capture clone, never the live slide. Inline selection
 * decoration can share the authored element's node, so renderers record its
 * original paint instead of asking export to guess which shadows are editor UI.
 *
 * On-screen strokes are widened to one device pixel of the LIVE zoom (see
 * `device-pixel-stroke`); an export renders at its own resolution and keeps the
 * authored widths, so the clone pins that device pixel to `0px`.
 */
export declare function prepareExportClone(root: HTMLElement): void;
//# sourceMappingURL=export-clone.d.ts.map