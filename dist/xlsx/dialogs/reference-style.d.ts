import { type CellAddress, type CellRange } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Whether the workbook shows references in R1C1. */
export declare function usesR1C1(ctx: EditorContext): boolean;
/** A stored A1 formula (no `=`) as a field shows it, with its `=`. */
export declare function formulaShown(ctx: EditorContext, formula: string, base: CellAddress): string;
/** What a field holds as a stored A1 formula, without its leading `=`. */
export declare function formulaTyped(ctx: EditorContext, text: string, base: CellAddress): string;
/** The cell R1C1 references typed in a range field are read from; undefined in A1. */
export declare function r1c1Base(ctx: EditorContext): CellAddress | undefined;
/** A range as a range field shows it: `A1:D5` in A1, absolute `R1C1:R5C4` in R1C1. */
export declare function rangeShown(ctx: EditorContext, range: CellRange): string;
/** An absolute A1 reference (`$A$1:$C$9`, `$1:$2`) as a range field shows it. */
export declare function referenceShown(ctx: EditorContext, reference: string): string;
/** A typed range reference in A1, R1C1 references read from the active cell. */
export declare function referenceTyped(ctx: EditorContext, text: string): string;
/** A list of A1 references (`A1:B2,C3`) as a field shows it: absolute R1C1 in R1C1. */
export declare function referenceListShown(ctx: EditorContext, references: readonly string[], separator: string): string;
/** A typed list of references back in A1 (as typed in A1), joined with `separator`. */
export declare function referenceListTyped(ctx: EditorContext, text: string, separator: string): string;
/** The top left cell of `ranges`, which a rule's relative references are measured from. */
export declare function rangesAnchor(ranges: readonly CellRange[]): CellAddress;
