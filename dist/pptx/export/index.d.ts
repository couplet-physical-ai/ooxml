/**
 * Framework-agnostic EXPORT helpers shared by the React, Vue, and Angular
 * `pptx-viewer` bindings. These are the PURE portions of the export pipeline  -
 * byte/string assembly and layout math  -  with zero DOM/browser dependency. The
 * DOM/canvas/Blob drivers (html2canvas capture, `getImageData`, object-URL
 * creation, print-window writing) stay in each binding.
 *
 * - gif:      `gif-encoder` (median-cut quantisation + LZW GIF89a byte encoder,
 *             plus pure frame-planning / dimension-clamp helpers).
 * - handouts: `handout-layout` (slides-per-page grid, A4 page geometry, cell
 *             positioning, pagination).
 * - notes:    `notes-page-layout` (per-slide notes-page thumbnail + text-area
 *             geometry in mm).
 * - pdf:      `pdf-notes-layout` (notes-page PDF point geometry, text wrapping,
 *             PDF content-stream fragments, escaping, layout constants).
 * - svg:      `svg-print` (self-contained SVG / print-HTML string assembly +
 *             XML escaping + data-URL).
 */
export * from './download-helpers.js';
export * from './clipboard-image.js';
export * from './presentation-save.js';
export * from './deck-json.js';
export * from './canvas-jpeg.js';
export * from './gif-encoder.js';
export * from './export-capture-decision.js';
export * from './handout-layout.js';
export * from './handout-master-chrome.js';
export * from './handout-chrome-html.js';
export * from './html-escape.js';
export * from './notes-page-layout.js';
export * from './pdf-notes-layout.js';
export * from './svg-print.js';
export * from './svg-file.js';
export * from './css-preprocessing.js';
export * from './canvas-color-fix.js';
export * from './html2canvas-clone.js';
export * from './pdf-slides.js';
export * from './pdf-vector-select.js';
export * from './pdf-vector-export-entry.js';
export * from './pdf-export-run.js';
export * from './pdf-export-diagnostics.js';
export * from './pdf-export-notice.js';
export { resolvePdfTextFont } from 'ooxml-core/pdf/write';
export * from './pdf-notes-builder.js';
export * from './pdf-page-size.js';
export * from './print-document.js';
export * from './print-window.js';
export * from './print-frame.js';
export * from './print-job.js';
export * from './video-plan.js';
export * from './video-format.js';
export * from './png-crc32.js';
export * from './png-chunk-builder.js';
export * from './png-row-filter.js';
export * from './streaming-png-encoder.js';
export * from './rasterize-foreign-object.js';
export * from './canvas-size-probe.js';
export * from '../render/canvas-area-cap.js';
export * from './rasterize-element-strategy.js';
export * from './rasterize-element-tiles.js';
export * from './rasterize-element.js';
export * from './export-root-size.js';
export * from './tile-row-stitch.js';
export * from './pdf-tile-placement.js';
export * from './rasterize-element-clamped.js';
export * from './rasterize-element-tiled-canvas.js';
export * from './raster-result-to-blob.js';
export * from './save-element-as-picture.js';
//# sourceMappingURL=index.d.ts.map