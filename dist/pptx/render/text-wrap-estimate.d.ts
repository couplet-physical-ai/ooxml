/**
 * Word wrapping for contexts where the real glyph advances cannot be measured.
 *
 * Some render targets have no text-measurement API available at the point the
 * layout is decided: a PDF content stream being assembled, or SVG labels that
 * must be laid out before the document is in a document. Both need to break a
 * string into lines that will roughly fit a width, and both are better served
 * by one approximation than by two that drift apart.
 *
 * This is deliberately not a substitute for measured text. Anything that can
 * measure (the paragraph renderers, which resolve real advances) must.
 *
 * @module text-wrap-estimate
 */
/**
 * Estimate the rendered width of a single line of `text` at `fontSize`,
 * without a real text-measurement API (see the module doc comment for when
 * that applies). Used to size layout reservations ahead of render, such as
 * how much horizontal space a chart must leave for its widest label.
 *
 * @param text - The line to measure. Only its own glyphs are considered; this
 *   does not wrap or split the string.
 * @param fontSize - Font size used to estimate glyph advances.
 * @returns The estimated width in the same units as `fontSize`.
 */
export declare function estimateTextWidth(text: string, fontSize: number): number;
/** Options for {@link wrapTextByEstimatedWidth}. */
export interface EstimatedWrapOptions {
    /**
     * Keep an empty line for each blank authored paragraph. Paginated text wants
     * the vertical gap preserved; a label centred in a shape does not.
     */
    keepBlankLines?: boolean;
}
/**
 * Break `text` into lines that approximately fit `maxWidth`.
 *
 * Authored line breaks are always honoured. Words are never split or dropped:
 * a single word longer than the line gets a line of its own and overflows,
 * which is what PowerPoint does too.
 *
 * @param text - The text to wrap.
 * @param maxWidth - Available width, in the same units as `fontSize`.
 * @param fontSize - Font size used to estimate glyph advances.
 * @param options - See {@link EstimatedWrapOptions}.
 * @returns The wrapped lines, empty when there is nothing to render.
 */
export declare function wrapTextByEstimatedWidth(text: string, maxWidth: number, fontSize: number, options?: EstimatedWrapOptions): string[];
//# sourceMappingURL=text-wrap-estimate.d.ts.map