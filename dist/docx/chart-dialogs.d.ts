import type { EditorView } from 'prosemirror-view';
import { type ThemeCatalog } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
export interface ChartDialogsHost {
    view(): EditorView | undefined;
    theme(): ThemeCatalog | undefined;
}
/** Insert Chart (`change` false) or Change Chart Type (`change` true). */
export declare function createChartTypeDialog(host: ChartDialogsHost, change: boolean): FormatDialog;
/** Edit Data: the selected chart's data sheet; each edit is applied at once as one undo step. */
export declare function createChartDataDialog(host: ChartDialogsHost): FormatDialog;
