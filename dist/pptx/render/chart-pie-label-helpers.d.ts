/**
 * chart-pie-label-helpers.ts: small pure helpers `chart-pie-labels` shares
 * between its inside, outside and bestFit placement paths (label font,
 * manual-drag offset, leader-line geometry). Split out to keep that module
 * within the repo's file-size limit.
 *
 * @module chart-pie-label-helpers
 */
import type { PptxChartShapeProps } from 'ooxml-core/pptx';
import type { ChartAnchorPoint } from './chart-manual-layout.js';
import type { PieLabelContent, PieLabelParams } from './chart-pie-labels.js';
import type { PieSliceGeometry, SvgLine, SvgText } from './chart-view-model.js';
/**
 * Resolve a label's SvgText font, starting from the given defaults (the
 * fixed inside/outside styling this module always used) and overriding with
 * a per-point txPr (C2-G1 data-label half) when the resolved label content
 * carries one. Returns every field required by `SvgText` so callers can
 * spread the result without a duplicate-key/optional-override conflict.
 */
export declare function labelTextStyle(content: PieLabelContent, defaults: Pick<SvgText, 'fontSize'> & Partial<Pick<SvgText, 'fontWeight'>>): Pick<SvgText, 'fontFamily' | 'fontSize' | 'fontWeight'>;
/**
 * Shift an automatic label point by its manual-layout drag, when both a
 * `layoutFor` resolver and the chart `frame` were given. The pie engine lays
 * out on a letterboxed `size x size` SVG square distinct from the element's
 * own box, so the offset is applied in frame-space and converted back.
 */
export declare function applyManualDrag(point: ChartAnchorPoint, pointIndex: number, params: PieLabelParams): ChartAnchorPoint;
/** A leader line from the slice's rim point to a label at `to`. */
export declare function leaderLine(slice: PieSliceGeometry, cx: number, cy: number, outerR: number, to: ChartAnchorPoint, style: PptxChartShapeProps | undefined): SvgLine;
//# sourceMappingURL=chart-pie-label-helpers.d.ts.map