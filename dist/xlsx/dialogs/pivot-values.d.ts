import type { PivotValueField } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/**
 * The Number Format button of Value Field Settings: opens Format Cells with only the Number tab
 * and keeps the chosen code (empty for General, which Excel stores as no format).
 */
export declare function pivotNumberFormatControl(ctx: EditorContext, initial: string | undefined, changed: () => void): {
    element: HTMLDivElement;
    read: () => string;
};
export declare const PIVOT_AGGREGATE_OPTIONS: readonly [readonly ['sum', 'Sum'], readonly ['count', 'Count'], readonly ['average', 'Average'], readonly ['min', 'Min'], readonly ['max', 'Max'], readonly ['product', 'Product'], readonly ['countNums', 'Count Numbers'], readonly ['stdDev', 'StdDev'], readonly ['stdDevp', 'StdDevp'], readonly ['var', 'Var'], readonly ['varp', 'Varp']];
/** Extra value controls share source fields, preserve imported captions, and keep a stable order. */
export declare function pivotValueControls(ctx: EditorContext, initial: readonly PivotValueField[], changed: () => void, initialFields?: readonly string[]): {
    host: HTMLDivElement;
    count: () => number;
    load: (names: string[]) => void;
    read: () => PivotValueField[];
};
