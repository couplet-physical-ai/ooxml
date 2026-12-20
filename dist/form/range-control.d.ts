export interface RangeControlOptions {
    label: string;
    value: number;
    valueText: string;
    min: number;
    max: number;
    step?: number;
    disabled: boolean;
    onInput(value: number): void;
    onChange(): void;
}
/** Native keyboard, pointer and accessibility behavior shared by Office range controls. */
export declare function rangeControl(options: RangeControlOptions): import("lit").TemplateResult<1>;
