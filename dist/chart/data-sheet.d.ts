import { type ChartDataSheet, type ChartDataSheetEdit } from 'ooxml-core/chart';
import { OfficeElement } from '../base.js';
import { type OfficeChartDataSheetHighlight, type OfficeChartDataSheetLabels } from './data-sheet-labels.js';
export type { OfficeChartDataChange, OfficeChartDataChangeEvent, OfficeChartDataSheetHighlight, OfficeChartDataSheetLabels, } from './data-sheet-labels.js';
/**
 * `<office-ui-chart-data-sheet>`: the categories x series table of a chart's "Edit Data" view,
 * shared by every product. Series names run across the header row, category labels down the
 * first column, values in between; the toolbar adds a category or a series and each header has a
 * remove button while more than one is left. Arrow keys, Enter, Tab, F2 and Escape behave as in
 * the spreadsheet PowerPoint opens; pasting a tab-separated block (from Excel, Word or this sheet)
 * fills cells from the focused one, adding the series and categories it needs. Values are read and
 * shown in `locale`'s number convention (the browser's when unset, as Office follows the system's); a value that is not a number is refused and the cell
 * restored. The host sets `data` (`{ categories, series: [{ name, values }] }`), `labels`
 * (translated), `highlight` and `disabled`, and maps `office-chart-data-change`
 * `{ edits, data }` onto its own chart model; the sheet shows the edited data at once and takes
 * whatever `data` the host sets next.
 */
export declare class OfficeUiChartDataSheet extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        data: {
            attribute: boolean;
        };
        highlight: {
            attribute: boolean;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        locale: {
            type: StringConstructor;
        };
    };
    data: ChartDataSheet;
    highlight: OfficeChartDataSheetHighlight | null;
    disabled: boolean;
    locale: string;
    private text;
    private mode;
    private invalid;
    private highlightKey;
    constructor();
    get labels(): OfficeChartDataSheetLabels;
    set labels(value: Partial<OfficeChartDataSheetLabels>);
    /** The number convention: `locale`, else the browser's, as Office follows the system locale. */
    private get language();
    private parse;
    /** The text a cell shows for the current data. */
    private cellText;
    /**
     * Applies `edits` to the shown data and emits them. Product subclasses override this to map
     * the edits onto their own model as well.
     */
    protected emitEdits(edits: ChartDataSheetEdit[]): void;
    private position;
    private commit;
    private focusCell;
    private onKeyDown;
    private onFocus;
    private onPaste;
    protected updated(): void;
    private cell;
    private removeButton;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineChartDataSheet: import("../index.js").Definer;
