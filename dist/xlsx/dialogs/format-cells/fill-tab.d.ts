import type { Color, Fill, PatternType } from 'ooxml-core/xlsx';
import type { FormatTab, TabInit } from 'ooxml-core/xlsx/ui';
export declare const PATTERNS: ReadonlyArray<readonly [PatternType, string]>;
/** The dialog's three fields for a fill. */
export declare function readFill(fill: Fill, dxf: boolean): {
    background?: Color;
    patternColor?: Color;
    pattern: PatternType;
};
export declare function buildFill(background: Color | undefined, patternColor: Color | undefined, pattern: PatternType, dxf: boolean): Fill;
export declare function fillTab(init: TabInit): FormatTab;
