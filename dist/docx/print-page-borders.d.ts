import type { PageBorders } from 'ooxml-core/docx';
import { type BorderPage } from 'ooxml-core/docx/pdf-export';
export { pageBorderRect, type BorderPage } from 'ooxml-core/docx/pdf-export';
/**
 * A positioned box drawing a section's page borders on one printed sheet, or null when the borders
 * do not show on this page (`w:display`) or no side has a line. Each side sits `w:space` points from
 * the page edge (default) or from the text margins (`offsetFrom="text"`). Art borders are drawn as
 * plain lines, as the document model reports. It never takes pointer events.
 */
export declare function pageBorderBox(page: BorderPage, borders: PageBorders): HTMLElement | null;
