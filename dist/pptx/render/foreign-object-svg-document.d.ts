import type { ExternalFontFaceCssResult, FontStyleDocumentLike, LinkStyleDocumentLike } from './foreign-object-font-embed.js';
import type { ComputedStyleReader } from './foreign-object-style-inline.js';
/** Options for {@link buildForeignObjectSvgBody}. */
export interface ForeignObjectSvgBodyOptions {
    /** Natural (unscaled, CSS px) content width. */
    width: number;
    /** Natural (unscaled, CSS px) content height. */
    height: number;
    /** Optional solid background painted behind the foreignObject content. */
    backgroundColor?: string;
    /** Defaults to `window.getComputedStyle`; injectable for tests. */
    readComputedStyle?: ComputedStyleReader;
    /**
     * The external font CSS ({@link collectExternalFontFaceCss}), when the caller already
     * collected it for several bodies of one document; collected here otherwise.
     */
    externalFonts?: ExternalFontFaceCssResult | Promise<ExternalFontFaceCssResult>;
    /**
     * Draw `element` without its own CSS transform (`transform`, `translate`, `rotate`, `scale`),
     * at its untransformed layout: for a slide stage scaled to fit the screen, so the body's
     * coordinates are the stage's own CSS px. Its content keeps every transform it has.
     */
    untransformedRoot?: boolean;
}
/** The reusable, size-independent SVG body, plus whether every image embedded cleanly. */
export interface ForeignObjectSvgBody {
    /** `<defs>` (font-faces) + optional background rect + `<foreignObject>` markup. */
    bodyMarkup: string;
    /** `false` when at least one image reference could not be inlined as `data:`. */
    allEmbedded: boolean;
    naturalWidth: number;
    naturalHeight: number;
}
/**
 * Wrap CSS text in a CDATA section. A literal `]]>` inside the text (an
 * external stylesheet or a deck font name can carry one) would end the
 * section early and let the rest parse as markup, so it is split across two
 * sections, which XML joins back into the original text.
 */
export declare function cssCdata(css: string): string;
/**
 * Build the reusable SVG body for `element`: clone it, inline every computed
 * style, embed fonts and images, and return the `<defs>` + background +
 * `foreignObject` markup ready to be wrapped by {@link wrapForeignObjectSvg}.
 *
 * `element` must be attached to `doc` so `getComputedStyle` resolves real
 * values; the clone this function produces is fully detached and never
 * mutates the live tree.
 */
export declare function buildForeignObjectSvgBody(element: HTMLElement, doc: Document & FontStyleDocumentLike & LinkStyleDocumentLike, options: ForeignObjectSvgBodyOptions): Promise<ForeignObjectSvgBody>;
/** {@link prepareForeignObjectClone}'s result: the styled, self-contained clone, not yet serialised. */
export interface PreparedForeignObjectClone {
    /** The detached clone, every computed style inlined and every image embedded. */
    clone: HTMLElement;
    /** The `@font-face` CSS the body's `<defs>` carries. */
    fontFaceCss: string;
    /** `false` when at least one image or external font could not be inlined as `data:`. */
    allEmbedded: boolean;
}
/**
 * The expensive half of {@link buildForeignObjectSvgBody}: clone `element`, inline every computed
 * style, embed its images and collect the font CSS. A caller drawing several pictures of one
 * stage prepares it once and serialises variants of the clone with {@link foreignObjectBodyMarkup}.
 */
export declare function prepareForeignObjectClone(element: HTMLElement, doc: Document & FontStyleDocumentLike & LinkStyleDocumentLike, options?: Pick<ForeignObjectSvgBodyOptions, 'readComputedStyle' | 'externalFonts' | 'untransformedRoot'>): Promise<PreparedForeignObjectClone>;
/**
 * The `<defs>` + background + `foreignObject` markup around `cloneMarkup` (a clone serialised
 * as XML), as {@link buildForeignObjectSvgBody} returns it.
 */
export declare function foreignObjectBodyMarkup(cloneMarkup: string, fontFaceCss: string, options: Pick<ForeignObjectSvgBodyOptions, 'width' | 'height' | 'backgroundColor'>): string;
/** A viewBox window into the body's natural coordinate space, for one output tile. */
export interface ForeignObjectTileWindow {
    /** Left edge of the window, in the body's natural (unscaled) coordinates. */
    viewBoxX: number;
    /** Top edge of the window, in the body's natural (unscaled) coordinates. */
    viewBoxY: number;
    /** Window width, in the body's natural (unscaled) coordinates. */
    viewBoxWidth: number;
    /** Window height, in the body's natural (unscaled) coordinates. */
    viewBoxHeight: number;
    /** Output raster width in device pixels for this tile. */
    outputWidth: number;
    /** Output raster height in device pixels for this tile. */
    outputHeight: number;
}
/**
 * Wrap a {@link ForeignObjectSvgBody.bodyMarkup} in an outer `<svg>` sized and
 * windowed for one output tile. For the common non-tiled case, pass a window
 * covering the full natural size with `outputWidth`/`outputHeight` at the
 * desired export scale.
 *
 * SECURITY: `bodyMarkup` carries DOM-derived text (cloned slide content, font
 * CSS), so the returned string must only reach a non-executing sink: an
 * `<img>` `data:image/svg+xml` source ({@link foreignObjectSvgToDataUrl} in
 * `export/rasterize-foreign-object.ts`, the only production caller) or an
 * XML-mode `DOMParser().parseFromString(xml, 'image/svg+xml')`. Both render
 * SVG in "image" context, which never executes embedded scripts. Never pass
 * this string to `innerHTML`/`outerHTML`, `document.write`, or an HTML-mode
 * parse.
 *
 * Every deck-derived value in `bodyMarkup` is already escaped by
 * {@link buildForeignObjectSvgBody}: slide text and attributes go through
 * `XMLSerializer`, the background colour through `escapeSvgAttr`, and font CSS
 * through {@link cssCdata}. The tile numbers are coerced with `Number`.
 */
export declare function wrapForeignObjectSvg(bodyMarkup: string, tile: ForeignObjectTileWindow): string;
//# sourceMappingURL=foreign-object-svg-document.d.ts.map