import { type HeaderFooterKind, type HeaderFooterSection, type PageViewLayout, type PageViewPage } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface BandOptions {
    ctx: EditorContext;
    doc: Document;
    layout: PageViewLayout;
    sheetIndex: number;
    fileName: string;
    date: Date;
}
/** The band element for a page's header or footer, positioned inside the page. */
export declare function renderBand(o: BandOptions, page: PageViewPage, kind: HeaderFooterKind): HTMLElement;
/**
 * Turns a band into three text boxes (the raw text, field codes visible) focused on `section`.
 * Leaving the band, or Enter, saves the sections to the page setup; Escape discards the edit.
 */
export declare function editBand(o: BandOptions, page: PageViewPage, band: HTMLElement, kind: HeaderFooterKind, section: HeaderFooterSection, done: () => void): void;
