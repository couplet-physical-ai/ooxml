/** Options for SVG print serialization. */
export interface SvgPrintOptions {
    /** Slide width in pixels. */
    width: number;
    /** Slide height in pixels. */
    height: number;
    /** Optional background colour for the slide. */
    backgroundColor?: string;
    /** Whether to inline all computed styles. Default: true. */
    inlineStyles?: boolean;
    /** Whether to embed external images as base64. Default: true. */
    embedImages?: boolean;
    /** Custom CSS to inject into the SVG. */
    customCss?: string;
}
/** Result of serializing a slide to SVG for printing. */
export interface SvgPrintResult {
    /** The complete SVG XML string. */
    svg: string;
    /** The width of the SVG in pixels. */
    width: number;
    /** The height of the SVG in pixels. */
    height: number;
}
/** Options for {@link buildPrintDocument}. */
export interface PrintDocumentOptions {
    title?: string;
    orientation?: 'landscape' | 'portrait';
    colorFilter?: string;
    /**
     * PowerPoint's Print > "Scale to Fit Paper". Defaults to `true` (the only
     * behavior this vector print path ever had before this option existed):
     * each slide's SVG shrinks/grows to fill its page while preserving aspect
     * ratio. `false` renders each SVG at its native `width`/`height` (px)
     * instead, which may overflow or under-fill the page.
     */
    scaleToFit?: boolean;
    /**
     * `@font-face` rules for the printed document, which cannot see the page's fonts.
     * The print stylesheet encodes `<` as a CSS escape before embedding these rules.
     */
    fontFaceCss?: string;
}
/** Escape a string for safe inclusion in XML/SVG content. */
export declare function escapeXml(text: string): string;
/**
 * Sanitize a caller-supplied CSS declaration before it is embedded into the
 * print stylesheet. Callers of this library only ever pass a handful of
 * known-literal `filter:` values, but this function is a public export, so
 * it cannot assume that holds; anything outside the safe character set
 * (e.g. an attempt to close the `<style>` tag) is dropped rather than
 * embedded.
 */
export declare function sanitizeCssDeclaration(value: string): string;
/**
 * Coerce a caller-supplied orientation to one of the two literal values it
 * is typed as. `PrintDocumentOptions.orientation` is typed as a union at
 * compile time, but this function is a public export reachable from plain
 * JS callers, so a runtime check keeps the value that reaches `@page` /
 * `<style>` interpolation confined to those two known-safe strings.
 */
export declare function sanitizeOrientation(value: 'landscape' | 'portrait'): 'landscape' | 'portrait';
/**
 * Guard against a malformed or tampered per-slide SVG string breaking out
 * of the `<section>` wrapper it's embedded in (unescaped) by
 * {@link buildPrintDocument}.
 *
 * This is deliberately an allow-list first, deny-list second check, not
 * just a deny-list: legitimate SVG produced by this library's own
 * `SvgExporter` render path is always a single well-formed `<svg>...</svg>`
 * root element, so anything that doesn't structurally look like that is
 * rejected outright. The deny-list then additionally screens for common
 * SVG-based script-injection vectors (`<script>`, `<foreignObject>` (which
 * can embed arbitrary HTML), `on*=` event handler attributes, `javascript:`
 * URIs) so a crafted-but-still-`<svg>...</svg>`-shaped payload is also
 * rejected.
 */
export declare function isSafeSvgMarkup(svg: string): boolean;
/**
 * Coerce a caller-supplied pixel dimension to a positive finite number before
 * it is interpolated into markup or a stylesheet. The parameters are typed as
 * `number`, but these functions are public exports reachable from plain JS,
 * so a string smuggled in as a "width" must not be able to close a `<style>`
 * or an attribute. Anything unusable becomes `1`.
 */
export declare function sanitizePixelDimension(value: number): number;
/**
 * Build print-ready CSS rules to inject into the SVG foreignObject. These
 * override browser defaults and ensure clean print output.
 */
export declare function buildPrintStyleSheet(width: number, height: number, customCss?: string): string;
/**
 * Generate a multi-page HTML document embedding all per-slide SVG strings,
 * suitable for print-to-PDF conversion. Each slide is placed in its own page
 * section with a page-break marker.
 *
 * @param svgs Array of per-slide SVG strings.
 * @param width Slide width in pixels.
 * @param height Slide height in pixels.
 */
export declare function buildPrintDocument(svgs: string[], width: number, height: number, options?: PrintDocumentOptions): string;
/** Convert an SVG string to a data URL. */
export declare function svgToDataUrl(svg: string): string;
//# sourceMappingURL=svg-print.d.ts.map