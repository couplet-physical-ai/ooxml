import { type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
import { type AddInDialogMode } from '../../ribbon/add-in-dialog.js';
import type { OfficeAddInSelection } from '../../ribbon/add-in-runtime-settings.js';
/** Reads the workbook shown when each request arrives, so a pane opened at launch keeps working. */
export declare function excelAddInSelection(ctx: EditorContext): OfficeAddInSelection;
export declare function openExcelAddIns(ctx: EditorContext, mode: AddInDialogMode): void;
export declare function addInCommands(): Command[];
