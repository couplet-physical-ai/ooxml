import { type PageSetup, type Worksheet } from 'ooxml-core/xlsx';
import { type PrintTitleSpan } from 'ooxml-core/xlsx';
export { headerTab } from './page-header.js';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface SetupTab {
    panel: HTMLElement;
    read(): Partial<PageSetup> | string;
}
/** Header / footer text without SpreadsheetML section codes (`&L`, `&C`, `&R`). */
export declare const plainHeader: (value: string | undefined) => string;
export declare function pageTab(ctx: EditorContext, setup: PageSetup): SetupTab;
export interface MarginsTab extends SetupTab {
    /** Center on page: horizontally and vertically. */
    centered(): {
        horizontalCentered: boolean;
        verticalCentered: boolean;
    };
}
export declare function marginsTab(ctx: EditorContext, setup: PageSetup, ws: Worksheet): MarginsTab;
export interface SheetTab extends SetupTab {
    titles(): {
        rows?: PrintTitleSpan | undefined;
        columns?: PrintTitleSpan | undefined;
    } | string | undefined;
    gridlines(): boolean;
    headings(): boolean;
}
export declare function sheetTab(ctx: EditorContext, setup: PageSetup, ws: Worksheet): SheetTab;
