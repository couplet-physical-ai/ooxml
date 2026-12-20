import { type DocumentModel, type DocxChart, type DocxChartDesignPick } from 'ooxml-core/docx';
type ThemeCatalog = DocumentModel['theme'];
export type ChartDesignGalleryKind = 'styles' | 'colors' | 'layouts';
/** The core pick a gallery item names, or undefined for an unknown item. */
export declare function chartDesignPick(kind: ChartDesignGalleryKind, item: string): DocxChartDesignPick | undefined;
/** Fills the galleries for the selected chart; `active` is false when it cannot be edited. */
export declare function syncChartDesignGalleries(panel: HTMLElement, chart: DocxChart | undefined, active: boolean, theme: ThemeCatalog | undefined): void;
export {};
