import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Restores the workbook editor's mounted add-ins and keeps them in step with its preferences. */
export declare function watchExcelAddIns(ctx: EditorContext): () => void;
