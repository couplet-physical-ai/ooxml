import type { EditorView } from 'prosemirror-view';
import { type ChartExFamily, type ChartTypeTarget } from 'ooxml-core/chart';
import { type DocxChart } from 'ooxml-core/docx';
import { type ChartDesignGalleryKind } from './chart-design-galleries.js';
import type { LocalizationKey } from './localization.js';
import type { RibbonAction } from './ribbon-action.js';
/** The chart types the picker offers, with their label keys, in Word's gallery order. */
export declare const DOCX_CHART_TYPES: ReadonlyArray<readonly [id: string, label: LocalizationKey]>;
/** The extended chart families, after the classic types as in Word's gallery; ids are `cx:<family>`. */
export declare const DOCX_CHART_EX_TYPES: ReadonlyArray<readonly [id: string, label: LocalizationKey]>;
/** The extended chart family a picker id names, or undefined for a classic type. */
export declare function chartExPickerFamily(type: string): ChartExFamily | undefined;
export declare const DOCX_CHART_GROUPINGS: ReadonlyArray<readonly [id: string, label: LocalizationKey]>;
/** Types whose grouping the picker offers. */
export declare const DOCX_GROUPED_CHART_TYPES: string[];
/** The type switch a picker choice asks for. */
export declare function chartTypeTarget(type: string, grouping: string): ChartTypeTarget;
/** The picker choice that describes `chart` (Change Chart Type opens on it). */
export declare function chartPickerChoice(chart: DocxChart): {
    type: string;
    grouping: string;
};
/** Applies `edit` to the selected chart; false when no editable chart is selected. */
export declare function editSelectedChart(view: EditorView, edit: (chart: DocxChart) => DocxChart): boolean;
/** Change Chart Type for the selected chart. */
export declare function setSelectedChartType(view: EditorView, type: string, grouping: string): boolean;
/** Chart Design > Legend: `none`, or a position (`r`, `t`, `l`, `b`). */
export declare function setSelectedChartLegend(view: EditorView, value: string): boolean;
/** Chart Design > Switch Row/Column: transposes categories and series on the selected chart. */
export declare function switchSelectedChartRowColumn(view: EditorView): boolean;
/** Chart Design > Add Chart Element: toggles chart title, legend, or data labels. */
export declare function toggleSelectedChartElement(view: EditorView, element: string): boolean;
/** Chart Design > Chart Styles, Change Colors or Quick Layout: the picked item, on the selected chart. */
export declare function applySelectedChartDesign(view: EditorView, gallery: ChartDesignGalleryKind, item: string): boolean;
/** A Chart Design action (legend, chart element, switch row/column) on the selected chart. */
export declare function runChartAction(view: EditorView, action: Extract<RibbonAction, {
    type: 'chart';
}>): void;
