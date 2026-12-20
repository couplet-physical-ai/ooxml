import { type ChartObject, type ChartType } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface InsertChartProps {
    type?: ChartType;
    change?: boolean;
}
export declare function openInsertChart(ctx: EditorContext, props?: InsertChartProps): Promise<ChartObject | undefined>;
