import { type ChartObject, type PivotChartButton } from 'ooxml-core/xlsx';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
export interface PivotChartFieldProps {
    chart: ChartObject;
    role: PivotChartButton;
    field: string;
}
export declare function openPivotChartField(ctx: EditorContext, props: PivotChartFieldProps): Promise<boolean | undefined> | undefined;
export declare function openPivotFieldFilter(ctx: EditorContext): Promise<boolean | undefined> | undefined;
