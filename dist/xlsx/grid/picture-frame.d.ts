import { type ImageObject, type ThemePalette } from 'ooxml-core/xlsx';
/** An authored empty effect list overrides the theme. Ordinary pictures stay on
 * the lightweight image path, without downloading the SVG paint engine. */
export declare function pictureNeedsStyleSvg(picture: ImageObject): boolean;
export declare function pictureStyleMarkup(picture: ImageObject, box: {
    w: number;
    h: number;
}, scale: number, theme: ThemePalette | undefined): string | undefined;
/** Keep the original paint node live for pixel effects and tile-size probes. */
export declare function pictureArt(doc: Document, picture: ImageObject, url: string, box: {
    w: number;
    h: number;
}): SVGSVGElement;
/** A clipped picture surface and its inherited or authored outer frame. */
export declare function paintPictureFrame(node: HTMLElement, picture: ImageObject, box: {
    w: number;
    h: number;
}, scale: number, theme: ThemePalette | undefined): HTMLElement | SVGElement;
