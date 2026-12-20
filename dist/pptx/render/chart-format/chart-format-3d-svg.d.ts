/**
 * An approximate drawing of a chart element's 3-D Format, as markup for the
 * effect images: PowerPoint renders bevels with real lighting, which a flat
 * SVG cannot. Seen from the front (every chart element's default camera) a
 * top bevel shows as light and shadow bands along the shape's edges and a
 * contour as an outline; the material and lighting rig only scale how strong
 * the bands are. Depth and the bottom bevel face away from the viewer and
 * are not drawn.
 *
 * @module render/chart-format/chart-format-3d-svg
 */
import type { PptxChartElementThreeD } from 'ooxml-core/pptx';
export interface BevelRect {
    x: number;
    y: number;
    w: number;
    h: number;
}
/** Restart the ids inside one image. */
export declare function resetBevelIds(): void;
/** The bevel and contour of `threeD` over `rects`, or `''` when nothing shows from the front. */
export declare function bevelMarkup(rects: readonly BevelRect[], threeD: PptxChartElementThreeD | undefined): string;
//# sourceMappingURL=chart-format-3d-svg.d.ts.map