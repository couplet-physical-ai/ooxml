import { OfficeElement } from '../base.js';
/**
 * Office status-bar zoom: zoom out, slider, zoom in, percentage and an optional fit button.
 * Attributes: `value` (percent, default 100), `min` (10), `max` (400), `step` (10, for the
 * buttons), `disabled`, `fit` (shows the fit button; its value is the button's name, e.g.
 * "Fit page to current window"), `label` (group name, default "Zoom"). `out-label`, `in-label` and
 * `slider-label` name the zoom-out button, zoom-in button and slider (English by default), so a
 * product can translate them.
 * User changes emit native `input` (slider drag) and `change` events with `value` updated;
 * the fit button emits `office-command` `{ command: 'zoom-fit' }`. Setting `value` never emits.
 */
export declare class OfficeUiZoomSlider extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        value: {
            type: NumberConstructor;
            reflect: boolean;
            noAccessor: boolean;
        };
        min: {
            type: NumberConstructor;
        };
        max: {
            type: NumberConstructor;
        };
        step: {
            type: NumberConstructor;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        fit: {
            type: StringConstructor;
            reflect: boolean;
        };
        label: {
            type: StringConstructor;
        };
        outLabel: {
            type: StringConstructor;
            attribute: string;
        };
        inLabel: {
            type: StringConstructor;
            attribute: string;
        };
        sliderLabel: {
            type: StringConstructor;
            attribute: string;
        };
    };
    min: number;
    max: number;
    step: number;
    disabled: boolean;
    fit: string | null;
    label: string | null;
    outLabel: string | null;
    inLabel: string | null;
    sliderLabel: string | null;
    private requested;
    constructor();
    get value(): number;
    set value(next: number);
    private get low();
    private get high();
    /** Office buttons snap to the next multiple of `step`, so 67% steps to 70%, not 77%. */
    private stepBy;
    private commit;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineZoomSlider: import("../index.js").Definer;
