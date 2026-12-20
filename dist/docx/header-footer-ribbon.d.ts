import type { DocumentModel } from 'ooxml-core/docx';
import type { HeaderFooterKind, HeaderFooterSlot } from './header-footer-commands.js';
export interface HeaderFooterContext {
    kind: HeaderFooterKind;
    slot: HeaderFooterSlot;
    index: number;
}
export declare function buildHeaderFooterPanel(panel: HTMLElement): void;
export declare function syncHeaderFooterRibbon(toolbar: HTMLElement, context: HeaderFooterContext | undefined, model: DocumentModel, editable: boolean): void;
