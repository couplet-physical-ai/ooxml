import { nothing, type TemplateResult } from 'lit';
import { type ChartExEditAction, type ChartExSpace } from 'ooxml-core/chart';
import type { chartExOptionsText } from './chartex-options-locales.js';
type Key = Parameters<typeof chartExOptionsText>[1];
/** What the element lends these templates. */
export interface OptionsHost {
    t(key: Key): string;
    send(action: ChartExEditAction): void;
    disabled: boolean;
    check(key: Key, value: boolean | undefined, change: (value: boolean) => void): TemplateResult;
    number(key: Key, value: number | undefined, change: (value: number | undefined) => void): TemplateResult;
}
/** Title, visibility, gridlines, number format and display units of the axis at `axisIndex`. */
export declare function chartExAxisOptions(host: OptionsHost, space: ChartExSpace, axisIndex: number): TemplateResult | typeof nothing;
/** The series name and the family options the shared element did not have before. */
export declare function chartExSeriesOptions(host: OptionsHost, space: ChartExSpace, seriesIndex: number): TemplateResult | typeof nothing;
export {};
