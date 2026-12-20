import type { LayoutParagraphBox, LayoutTableBox } from 'ooxml-core/docx/layout';
/**
 * Draws one table fragment: cells at their grid positions with shading and the document's
 * borders (no gridlines, as Word prints), content inset by cell margins and aligned vertically.
 * Each cell draws its top and left edges; the last cell of a row adds its right edge and the
 * fragment's last row its bottom, so shared edges are drawn once.
 */
export declare function renderTable(box: LayoutTableBox, columnWidthPx: number, renderParagraph: (paragraph: LayoutParagraphBox, contentXPx: number) => HTMLElement | null, 
/** Where the left edge of the space the table is placed in is on the page. */
originXPx?: number): HTMLElement;
