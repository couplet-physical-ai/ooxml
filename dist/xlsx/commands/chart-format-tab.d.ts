import { type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
/** The Chart Elements entries of the selected chart, captioned in the display language. */
export declare function chartElementOptions(ctx: EditorContext): {
    value: string;
    label: string;
}[];
/** The element the tab formats: the one picked in Chart Elements, else the chart area. */
export declare function chartFormatTarget(ctx: EditorContext): {
    chart: import("ooxml-core/xlsx").ChartObject;
    index: number;
    space: import("ooxml-core/chart").ChartSpace;
    sheet: number;
    key: string;
    target: import("ooxml-core/chart").ChartFormatTarget;
} | undefined;
export type ChartFormatTabTarget = NonNullable<ReturnType<typeof chartFormatTarget>>;
export declare const chartFormatActions: {
    readonly 'chart.format-selection': 'Format Selection';
    readonly 'chart.reset-style': 'Reset to Match Style';
    readonly 'chart.shape-style': 'Shape Styles';
    readonly 'chart.shape-fill': 'Shape Fill';
    readonly 'chart.shape-outline': 'Shape Outline';
    readonly 'chart.shape-effects': 'Shape Effects';
    readonly 'chart.word-art-style': 'WordArt Styles';
    readonly 'chart.text-fill': 'Text Fill';
    readonly 'chart.text-outline': 'Text Outline';
    readonly 'chart.size': 'Size';
};
export type ChartFormatAction = keyof typeof chartFormatActions;
export declare function chartFormatTabCommands(): Command[];
