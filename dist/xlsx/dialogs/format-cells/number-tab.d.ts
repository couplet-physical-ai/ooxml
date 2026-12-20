import { type CellValue } from 'ooxml-core/xlsx';
import type { FormatTab, TabInit } from 'ooxml-core/xlsx/ui';
export declare function format(value: CellValue, code: string, date1904: boolean): {
    text: string;
    color?: string;
};
export declare function numberTab(init: TabInit): FormatTab;
