import { OfficeElement } from '../base.js';
export interface OfficeChartType {
    id: string;
    label: string;
}
/** What the picker edits. `data` is only present when the host asked for the data editor. */
export interface OfficeChartValue {
    type: string;
    grouping: string;
    title: string;
    data?: string;
}
/**
 * Draws a chart as SVG markup for the current choices; `size` is the box in pixels. `tile` is true
 * for a chart type tile, which the gallery scales down: leave out the title and legend.
 */
export type OfficeChartPreview = (value: OfficeChartValue, size: {
    width: number;
    height: number;
}, tile: boolean) => string;
export interface OfficeChartPickerLabels {
    chartType: string;
    grouping: string;
    title: string;
    data: string;
    dataHint: string;
    preview: string;
}
/**
 * `<office-ui-chart-picker>`: the body of every product's Insert Chart and Change Chart Type
 * dialog. It owns the chart type gallery, grouping, title, an optional data editor and a live
 * preview; the product owns the dialog around it, the OK and Cancel buttons and the chart
 * model. The host sets `types`, `groupings`, `groupedTypes` (the type ids that offer a grouping),
 * `labels` (translated) and `drawPreview`, which returns SVG for the current choices and is also
 * called once per type tile with `value.type` set to that tile. Read and write the choices with
 * `value`; leave `value.data` undefined when the numbers come from elsewhere (a spreadsheet
 * selection) and set it to a string to show the data editor. `change-only` hides the title and
 * data fields, as Change Chart Type keeps the chart's own.
 *
 * Emits `office-chart-change` with the value as `detail` on every edit.
 */
export declare class OfficeUiChartPicker extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        changeOnly: {
            type: BooleanConstructor;
            attribute: string;
            reflect: boolean;
        };
    };
    /** Hides the title and data fields. */
    changeOnly: boolean;
    private choice;
    private typeList;
    private groupingList;
    private grouped;
    private text;
    private draw;
    constructor();
    get types(): readonly OfficeChartType[];
    set types(value: readonly OfficeChartType[]);
    get groupings(): readonly OfficeChartType[];
    set groupings(value: readonly OfficeChartType[]);
    get groupedTypes(): readonly string[];
    set groupedTypes(value: readonly string[]);
    get labels(): OfficeChartPickerLabels;
    set labels(value: Partial<OfficeChartPickerLabels>);
    get drawPreview(): OfficeChartPreview | undefined;
    set drawPreview(value: OfficeChartPreview | undefined);
    get value(): OfficeChartValue;
    set value(value: OfficeChartValue);
    private edit;
    private picked;
    private svg;
    protected updated(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineChartPicker: import("../index.js").Definer;
