import type { DrawingFill } from 'ooxml-core/drawingml';
import { type PictureMedia, type PicturePaintContext } from '../picture-paint.js';
import type { SmartArtRenderReport } from './smartart-svg.js';
export type DiagramPictureResolver = (partName: string) => string | PictureMedia | undefined;
/** Shared picture paint server for source crop, ordered effects and tile layout. */
export declare function diagramPictureFill(doc: Document, defs: SVGDefsElement, fill: Extract<DrawingFill, {
    kind: 'picture';
}>, part: string | undefined, resolve: DiagramPictureResolver | undefined, report: SmartArtRenderReport, context?: PicturePaintContext): string | undefined;
