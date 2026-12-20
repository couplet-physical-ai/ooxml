import type { VisioPage } from 'ooxml-core/visio';
/**
 * Zoom that fits a page into the drawing window, as Visio's Fit to Window (whole page, never
 * enlarged past 100%) or Page Width (fills the width and scrolls vertically).
 */
export declare function fitZoom(viewport: HTMLElement, page: VisioPage, mode: 'page' | 'width'): number;
