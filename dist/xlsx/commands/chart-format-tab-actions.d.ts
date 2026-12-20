import { type EditorContext } from 'ooxml-core/xlsx/ui';
import type { ChartFormatAction, ChartFormatTabTarget } from './chart-format-tab.js';
export declare function runChartFormat(ctx: EditorContext, chart: ChartFormatTabTarget, id: ChartFormatAction, arg: unknown, current: (ctx: EditorContext) => ChartFormatTabTarget | undefined): Promise<void>;
