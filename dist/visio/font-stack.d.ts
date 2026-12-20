/**
 * The CSS `font-family` list text is painted and measured with: the drawing's family first, then
 * its metric-compatible substitutes (Calibri, then Carlito; Cambria, then Caladea) and a generic
 * family. A reader without the Office font gets the clone, installed or loaded by the webfont
 * fallback (`googleFonts`), so line breaks follow the saved metrics instead of the browser's
 * default face. Painting and the canvas measurer must use the same list, or wrapping and the
 * drawn glyphs disagree.
 */
export declare function visioFontStack(family: string): string;
/**
 * The renderer paints a drawing family as its substitute list; the PDF keeps choosing its
 * standard or supplied font by the drawing's own family, as before that list existed. Any other
 * list (a converted metafile's) is read as written.
 */
export declare function drawingFontFamily(value: string): string;
/** The first family of a CSS `font-family` list, unquoted (the drawing's own family). */
export declare function primaryFontFamily(value: string): string;
