import type { EditorView } from 'prosemirror-view';
import { type ThemeCatalog } from 'ooxml-core/docx';
import { type OfficeUiChartFormatPane } from '../chart/format-pane.js';
import type { EditorLocale } from './localization.js';
export interface ChartFormatPaneHost {
    view(): EditorView | undefined;
    theme(): ThemeCatalog | undefined;
    locale(): EditorLocale;
    /** Whether the body takes edits (not read-only). */
    canEdit(): boolean;
}
export interface DocxChartFormatPane {
    element: OfficeUiChartFormatPane;
    readonly isOpen: boolean;
    /** Opens the pane for the selected chart, on `target` (`chartArea` by default). */
    open(target?: string): void;
    close(): void;
    /** Repaints from the selected chart; closes the pane when no chart is selected. */
    refresh(): void;
}
/** The docked Format pane of the selected chart. */
export declare function createChartFormatPane(host: ChartFormatPaneHost): DocxChartFormatPane;
