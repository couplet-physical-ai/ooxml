import { type ChartExFamily } from 'ooxml-core/chart';
import { type CellValue, type ChartObject } from 'ooxml-core/xlsx';
export declare const MAP_APPROXIMATION_NOTICE = "Map outlines here are approximate. Office draws a new map only after it adds map data through its online service.";
/** Extract the ChartEx family from a picker type id (`cx:<family>`), or undefined for classic charts. */
export declare function chartExFamilyFromPickerType(type: string): ChartExFamily | undefined;
/** Map an embedded chart's type back to the Insert Chart picker id (`cx:<family>` for ChartEx). */
export declare function pickerTypeFromEmbeddedChart(chart: ChartObject): string;
/** Render a ChartEx grid preview SVG (`tile` omits title and legend for the gallery tile). */
export declare function gridChartExSvg(rows: readonly (readonly CellValue[])[], family: ChartExFamily, width: number, height: number, options?: {
    title?: string;
    tile?: boolean;
}): string;
/** Build an embedded `.xlsx` workbook holding `rows` and one ChartEx chart of `family`. */
export declare function gridChartExWorkbook(rows: readonly (readonly CellValue[])[], family: ChartExFamily, options?: {
    title?: string;
}): Promise<Uint8Array | undefined>;
