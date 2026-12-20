/** The deck font: the first family of the resolved CSS list, unquoted. */
export declare function deckFamilyOf(fontFamily: string | undefined): string | undefined;
/**
 * Whether the browser paints `family` itself rather than a stand-in: a string set in
 * `family` followed by one fallback measures differently from the fallback alone only when
 * the family exists, checked against two fallbacks so a family that equals one of them is
 * still seen.
 */
export declare function isFamilyPainted(ctx: CanvasRenderingContext2D, family: string): boolean;
/**
 * Whether a run in `fontFamily` (a CSS list, deck font first) takes its width from the deck
 * font's measured advances because the browser paints a stand-in: then its spacing depends on
 * which stand-in is loaded (see `text-tracking-settle.ts`).
 */
export declare function isDeckFontSubstituted(fontFamily: string | undefined): boolean;
/**
 * The letter-spacing (CSS px) that gives `text` the width the deck font has in PowerPoint,
 * or `undefined` when the deck font is painted, was not measured, or the text needs
 * a glyph outside the measured range.
 *
 * @param natural The width (px) the browser paints `text` at without any spacing.
 */
export declare function resolveDesignTrackingPx(ctx: CanvasRenderingContext2D, text: string, deckFamily: string | undefined, sizePx: number, bold: boolean, natural: number): number | undefined;
/** Test hook. */
export declare function resetDesignTrackingCache(): void;
//# sourceMappingURL=text-design-tracking.d.ts.map