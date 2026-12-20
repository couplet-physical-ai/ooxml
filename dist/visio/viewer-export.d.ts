import type { VisioDocument } from 'ooxml-core/visio';
/** Raster resolution of PNG output and of PDF picture-page fallbacks; large pages are scaled down to the canvas cap. */
export declare const EXPORT_DPI = 150;
/** Pixel size of a page at `dpi`, scaled down so neither side exceeds the canvas cap. */
export declare function rasterSize(widthIn: number, heightIn: number, dpi?: number): {
    width: number;
    height: number;
};
/** Draw one exported page SVG on a white canvas. Resolves once the image has loaded. */
export declare function rasterizePage(doc: Document, model: VisioDocument, pageIndex: number, dpi?: number): Promise<HTMLCanvasElement>;
/** The current page as a PNG picture. */
export declare function exportPagePng(doc: Document, model: VisioDocument, pageIndex: number): Promise<Blob>;
