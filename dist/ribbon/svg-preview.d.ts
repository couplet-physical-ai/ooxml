/** Escape text for an SVG text node or attribute. */
export declare function escapeSvgText(text: string): string;
/** A colour safe to put in an attribute: hex, rgb()/rgba(), or `none`. */
export declare function safeColor(color: string | undefined, fallback?: string): string;
export { renderSvgPreview as svgTile } from 'ooxml-core/drawingml';
