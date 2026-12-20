import type { BorderStyle } from 'ooxml-core/xlsx';
import type { FormatTab, TabInit } from 'ooxml-core/xlsx/ui';
export declare const LINE_STYLES: ReadonlyArray<readonly [BorderStyle | 'none', string, string]>;
export declare function borderTab(init: TabInit): FormatTab;
