import type { ViewportFitOptions } from '../viewport-fit.js';
/** Ordinary editor layout, based on the React binding. Hosts may override fit. */
export declare const EDITOR_VIEWPORT_FIT: Required<ViewportFitOptions>;
/**
 * The editor fit policy for a viewport of this width. A phone insets the slide 12px from each
 * edge, as PowerPoint mobile does, instead of the desktop 4px that read as "touching the
 * edge". Pass the result as the `defaults` of `calculateViewportFit` / `resolveViewportFitOptions`;
 * a host's own `fitPadding` still wins over it.
 */
export declare function editorViewportFitFor(viewportWidth: number): Required<ViewportFitOptions>;
export declare const EDITOR_SLIDE_RAIL_WIDTH = 180;
export declare const EDITOR_THUMBNAIL_WIDTH = 132;
export declare const EDITOR_THUMBNAIL_ROW_CHROME = 6;
export declare const EDITOR_THUMBNAIL_GAP = 4;
export declare const EDITOR_THUMBNAIL_NUMBER_HEIGHT = 15;
/** Reserve the border, number column, gap and padding before sizing the preview. */
export declare function editorThumbnailWidth(railWidth?: number): number;
export declare function editorThumbnailHeight(canvasWidth: number, canvasHeight: number, width?: number): number;
/** Size of a slide thumbnail and the scale its slide stage is drawn at. */
export interface SlideThumbnailLayout {
    width: number;
    height: number;
    scale: number;
}
/**
 * Lay out a slide thumbnail `width` pixels wide at the deck's aspect ratio. Every binding's
 * `SlideThumbnail` draws the full-size slide stage scaled by `scale` inside a `width` by `height`
 * box, so a thumbnail matches the slide at any width a host picks.
 */
export declare function slideThumbnailLayout(canvasWidth: number, canvasHeight: number, width?: number): SlideThumbnailLayout;
export declare function editorThumbnailStep(canvasWidth: number, canvasHeight: number, width?: number): number;
//# sourceMappingURL=metrics.d.ts.map