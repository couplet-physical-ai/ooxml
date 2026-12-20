import { nothing, type TemplateResult } from 'lit';
import { type ChartExEditAction, type ChartExSpace } from 'ooxml-core/chart';
import { OfficeElement } from '../base.js';
export type ChartExEditEvent = CustomEvent<{
    action: ChartExEditAction;
}>;
export declare class OfficeUiChartExOptions extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        space: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
    };
    space: ChartExSpace | undefined;
    locale: string | undefined;
    disabled: boolean;
    private seriesIndex;
    private axisIndex;
    private pointIndex;
    private send;
    private t;
    private check;
    private number;
    private host;
    protected render(): TemplateResult | typeof nothing;
}
export declare const defineChartExOptions: import("../index.js").Definer;
