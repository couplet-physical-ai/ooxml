/** PowerPoint adapter for the shared, strict chart marker geometry. */
import { type MarkerShapeInput as SharedMarkerShapeInput } from 'ooxml-core/chart';
import type { ChartPartRef, SvgCircle, SvgPath, SvgPolygon, SvgRect } from './chart-view-model.js';
export { automaticMarkerSymbol, markerOutline } from 'ooxml-core/chart';
export type MarkerPrimitive = SvgCircle | SvgRect | SvgPath | SvgPolygon;
export type MarkerShapeInput = SharedMarkerShapeInput<ChartPartRef>;
export declare function buildMarkerPrimitive(input: MarkerShapeInput): MarkerPrimitive | null;
//# sourceMappingURL=chart-marker-shape.d.ts.map