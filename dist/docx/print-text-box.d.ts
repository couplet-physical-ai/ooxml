import type { LayoutBlockBox, TextBoxLayout } from 'ooxml-core/docx/layout';
/** Draws one laid-out block at a column width, as a Print Layout page draws its body blocks. */
export type PrintBlock = (block: LayoutBlockBox, widthPx: number, originXPx: number) => HTMLElement;
/**
 * A text box's lines, placed as the page engine laid them out (`TextBoxLayout`): clipped to the
 * shape's text rectangle as Word clips overflowing text, turned a quarter for vertical text, and in
 * `color` where the runs set none.
 */
export declare function textBoxLayer(layout: TextBoxLayout, color: string | undefined, renderBlock: PrintBlock, 
/** Where the picture holding the box has its left edge on the page. */
originXPx?: number, 
/** Where it has its top edge on the page, which the leaders of turned text are gridded from. */
originYPx?: number): HTMLElement;
