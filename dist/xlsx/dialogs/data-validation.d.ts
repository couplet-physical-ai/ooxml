import { type DataValidation } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function dataValidationDialog(ctx: EditorContext): Promise<DataValidation | null | undefined>;
