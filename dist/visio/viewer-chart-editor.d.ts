import { type ChartSpace, type ChartExSpace } from 'ooxml-core/chart';
import { type OfficeUiChartDataSheet } from '../chart/data-sheet.js';
import { type OfficeUiChartFormatPane } from '../chart/format-pane.js';
import { type ChartObjectData, type ChartTarget, type RasterizeSvg } from './viewer-insert-chart.js';
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
/** Which view the editor opens: the chart's data sheet or its Format pane. */
export type ChartEditMode = 'data' | 'format';
/**
 * Edit Data and Format Chart for an embedded chart object (Insert > Chart): the shared
 * `office-ui-chart-data-sheet` and `office-ui-chart-format-pane` over the chart part of the
 * embedded workbook, read as a `ChartSpace`. Data edits go through the data sheet model
 * (`applyChartSpaceDataSheetEdits`), formatting through `applyChartEditIntent`; a live preview
 * draws the edited part. OK writes the workbook again (`writeEmbeddedChartSpace`: the cells and
 * references follow a data edit), draws its metafile preview as the canvas will show it and hands
 * both to `submit`, which replaces the object. Formatting the part does not model (effects, 3-D,
 * text) is kept as it was.
 */
export declare class ChartObjectEditor {
    #private;
    private readonly locale;
    readonly dialog: Dialog;
    readonly sheet: OfficeUiChartDataSheet;
    readonly pane: OfficeUiChartFormatPane;
    readonly preview: HTMLElement;
    readonly error: HTMLElement;
    constructor(root: ShadowRoot, submit: (data: ChartObjectData, target: ChartTarget) => Promise<void>, rasterize?: RasterizeSvg, locale?: () => string | undefined);
    /** The edited chart part, while the editor is open. */
    get space(): ChartSpace | undefined;
    get chartExSpace(): ChartExSpace | undefined;
    /** The chart being edited while the editor is open, so a host can close it if the shape goes. */
    get target(): ChartTarget | undefined;
    /** Open `mode` for the chart object's workbook; false when the workbook holds no chart. */
    open(mode: ChartEditMode, target: ChartTarget, workbook: Uint8Array): Promise<boolean>;
    close(): void;
}
export {};
