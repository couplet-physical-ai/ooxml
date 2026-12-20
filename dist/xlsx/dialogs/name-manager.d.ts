import { type DefinedName } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** A name's current value as the Name Manager shows it (errors as `#REF!` etc.). */
export declare function nameValue(ctx: EditorContext, name: DefinedName): {
    text: string;
    error: boolean;
};
export declare const visibleNames: (names: readonly DefinedName[]) => DefinedName[];
export declare function openNameManager(ctx: EditorContext): Promise<undefined>;
