import type { RenderedGradient, SvgTextLine } from '../../index.js';
/**
 * DOM assembly for the SmartArt drawing-shapes and fallback layout paths. The
 * line geometry itself comes from `pptx-viewer-shared` (`projectDrawingShapes`
 * for the cached path, `smartArtNodeLabel` for the fallback layout); this file
 * only turns it into elements.
 */
export type { SvgTextLine };
/** Options for {@link appendSvgTextLines}. */
export interface SvgTextLinesOptions {
    /** Lines to draw, each already carrying its own baseline. */
    lines: SvgTextLine[];
    /** Centre x of the block (text anchor). */
    x: number;
    fill: string;
    fontSize: number;
    /** SVG `font-family`. Omitted when unset. */
    fontFamily?: string;
    /** SVG `text-anchor`. Defaults to `middle`. */
    textAnchor?: 'start' | 'middle' | 'end';
    /** SVG `dominant-baseline`. Defaults to `central`. */
    dominantBaseline?: 'auto' | 'hanging' | 'central';
    /** SVG `font-weight`. Omitted when unset. */
    fontWeight?: number;
    /** SVG `font-style`. Omitted when unset. */
    fontStyle?: string;
}
/**
 * Append a `<text>` built from already-positioned lines. Shapes whose label
 * geometry was resolved upstream (the cached drawing-shape path, or the shared
 * `smartArtNodeLabel` decision function) come in this way, so nothing here
 * recomputes it.
 */
export declare function appendSvgTextLines(doc: Document, parent: SVGElement, options: SvgTextLinesOptions): void;
/**
 * Build the `<defs>` element holding a cached shape's gradient paint server.
 *
 * Everything about the gradient (kind, axis endpoints from the OOXML angle,
 * stops) is resolved by the shared projection; this only creates the nodes.
 */
export declare function buildSvgGradientDefs(doc: Document, gradient: RenderedGradient): SVGElement;
/** Inline style applied to every SmartArt SVG so it fills the element box. */
export declare const SMARTART_SVG_STYLE = "width:100%;height:100%;pointer-events:none;display:block";
//# sourceMappingURL=smartart-svg.d.ts.map