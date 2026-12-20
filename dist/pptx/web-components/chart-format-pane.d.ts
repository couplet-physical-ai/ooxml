import type { PptxChartData } from 'ooxml-core/pptx';
export type ChartFormatPaneTranslate = (key: string, params?: Readonly<Record<string, string | number>>) => string;
export interface PptxUiChartFormatPaneElement extends HTMLElement {
    /** The selected chart's model. */
    chartData: PptxChartData | undefined;
    /** The element the pane formats (`chartArea`, `series:0`, `axis:1`, ...). */
    target: string;
    translateLabel: ChartFormatPaneTranslate;
    disabled: boolean;
}
/** A committed edit: the whole new chart model, for the host's update + history path. */
export type ChartFormatChangeEvent = CustomEvent<{
    chartData: PptxChartData;
    target: string;
}>;
/** The element picker chose another element. */
export type ChartFormatTargetEvent = CustomEvent<{
    target: string;
}>;
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-chart-format-pane': PptxUiChartFormatPaneElement;
    }
}
/**
 * `pptx-ui-chart-format-pane`: PowerPoint's chart Format task pane (Format
 * Chart Area, Format Data Series, Format Axis, ...), a thin subclass of the
 * shared `office-ui-chart-format-pane`. It reads `chartData` through
 * {@link pptxChartFormatSource} and maps each committed edit onto the pptx
 * chart operations (`applyChartFormatEdit`), firing `chart-format-change`
 * with the whole new chart model; the host applies it and keeps history.
 * Docked at the editor's right edge, a bottom sheet on narrow screens;
 * `inline` lays it out in flow. Keeps PowerPoint's tags, events and ids.
 */
export declare function definePptxChartFormatPane(registry: CustomElementRegistry): void;
//# sourceMappingURL=chart-format-pane.d.ts.map