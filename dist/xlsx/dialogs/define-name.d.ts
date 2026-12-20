import { type DefinedName } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface DefineNameProps {
    name?: string;
    localSheet?: number;
}
/** `=Sheet1!$A$1:$B$2` for the current selection. */
export declare function selectionReference(ctx: EditorContext): string;
export declare function openDefineName(ctx: EditorContext, props?: DefineNameProps): Promise<DefinedName | undefined>;
