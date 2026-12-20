import type { OfficeUiChartPicker } from '../../dialog/chart-picker.js';
import type { InsertChartGrouping, InsertChartKind } from '../render/index.js';
import type { InsertDialogTranslate } from '../../dialog/insert-dialog-frame.js';
/** Insert and Change Chart Type use the same labels and stacking choices. */
export declare function configureChartPicker(picker: OfficeUiChartPicker, types: readonly {
    id: string;
    labelKey: string;
    label: string;
}[], text: (key: string, fallback: string) => string): void;
/** What Insert hands the host: build the chart with `createDefaultChartElement(kind, _, rest)`. */
export interface InsertChartDialogDetail {
    kind: InsertChartKind;
    title: string;
    grouping: InsertChartGrouping;
}
export type InsertChartDialogInsertEvent = CustomEvent<InsertChartDialogDetail>;
export interface PptxUiInsertChartDialogElement extends HTMLElement {
    open: boolean;
    /** The chart type selected when the dialog opens. */
    kind: InsertChartKind;
    translateLabel: InsertDialogTranslate | undefined;
}
/**
 * `pptx-ui-insert-chart-dialog`: PowerPoint's Insert Chart dialog, the shared
 * `office-ui-chart-picker` (type gallery with live previews drawn by the slide's chart
 * renderer, grouping, title) in the shared dialog. Controlled: the host sets `open` (and
 * optionally `kind` and `translateLabel`); Insert emits `insert-chart` with
 * {@link InsertChartDialogDetail}, and every close (Insert, Cancel, Escape, the backdrop)
 * emits `dialog-close` so the host clears its open state. The host inserts the chart.
 */
export declare function definePptxInsertChartDialog(registry: CustomElementRegistry): void;
//# sourceMappingURL=insert-chart-dialog.d.ts.map