import { type CellAddress, type CellRange } from 'ooxml-core/xlsx';
import { type SpecialKind } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Selects a range on a sheet, switching sheets when needed. */
export declare function selectOn(ctx: EditorContext, sheet: number, range: CellRange): void;
/** Resolves `A1`, `A1:B2`, `Sheet!A1`, `'My Sheet'!$A$1` or a defined name to a sheet and range. */
export declare function resolveReference(ctx: EditorContext, input: string, depth?: number, r1c1Base?: CellAddress, sheet?: number): {
    sheet: number;
    range: CellRange;
} | undefined;
export declare function openGoTo(ctx: EditorContext): Promise<string | undefined>;
export declare function openGoToSpecial(ctx: EditorContext): Promise<SpecialKind | undefined>;
