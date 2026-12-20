import type { DifferentialStyle } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import type { FormatCellsProps } from 'ooxml-core/xlsx/ui';
export type { FormatCellsProps, FormatTabId } from 'ooxml-core/xlsx/ui';
export declare function openFormatCells(ctx: EditorContext, props?: FormatCellsProps): Promise<true | DifferentialStyle | undefined>;
export declare function registerFormatCellsDialogs(ctx: EditorContext): void;
