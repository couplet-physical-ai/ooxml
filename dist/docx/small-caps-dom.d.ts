/**
 * The CSS of a lowercase piece of a small-caps run of `sizePt`: a capital at Word's size for it.
 * The editing view's decoration for a piece shares its element with the run's own decoration, whose
 * font size would win; the size is important so the piece's holds.
 */
export declare const smallCapsPieceCss: (sizePt: number | undefined) => string;
/**
 * Small caps as Word draws them (#450): each lowercase letter (and the spaces among them) as a
 * capital at Word's small-caps size (0.8 of the run's, on a half point), the rest at full size, in the font's own capitals, where the
 * browser's `font-variant-caps` would draw the font's small-cap glyphs or its own synthesis. The
 * text content stays the source text. Print Layout, previews and the editing view share this.
 */
export declare function smallCapsNodes(text: string, sizePt?: number): (Text | HTMLElement)[];
/** Replaces `el`'s content with `text` drawn in small caps. */
export declare function appendSmallCaps(el: HTMLElement, text: string, sizePt?: number): void;
/** Draws every text node under `root` in small caps. */
export declare function applySmallCaps(root: Node, sizePt?: number): void;
