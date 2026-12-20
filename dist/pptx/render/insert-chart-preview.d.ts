/**
 * insert-chart-preview.ts: the previews of the PowerPoint Insert Chart dialog. Each one is the
 * chart `createDefaultChartElement` would insert for the dialog's choices, drawn by the same view
 * model and SVG projector the slide uses (`buildChartViewModel`, `renderChartViewModelSvg`), and
 * handed to the shared `office-ui-chart-picker` as markup.
 *
 * @module insert-chart-preview
 */
import type { PptxChartData } from 'ooxml-core/pptx';
/** The choices a preview draws (the shared picker's `OfficeChartValue`). */
export interface InsertChartPreviewValue {
    type: string;
    grouping: string;
    title: string;
}
/**
 * SVG markup of the chart the dialog would insert, at `size`. A `tile` leaves out the title and
 * legend (the gallery scales it down). Empty for a chart the projector cannot draw.
 */
export declare function insertChartPreviewSvg(doc: Document, value: InsertChartPreviewValue, size: {
    width: number;
    height: number;
}, tile: boolean, translate?: (key: string) => string, current?: PptxChartData): string;
//# sourceMappingURL=insert-chart-preview.d.ts.map