import type { PicturePaintContext } from '../picture-paint.js';
import { type DiagramPictureResolver } from './smartart-picture.js';
import type { DrawingFill } from 'ooxml-core/drawingml';
import { type SchemeColors, type SmartArtRenderReport } from './smartart-svg.js';
/** Each SVG owns its paint servers; ids remain distinct when several diagrams share a document. */
export declare function diagramFill(doc: Document, defs: SVGDefsElement, fill: DrawingFill | undefined, scheme: SchemeColors, report: SmartArtRenderReport, pictureParts?: Readonly<Record<string, string>>, resolvePicture?: DiagramPictureResolver, pictureContext?: PicturePaintContext): string;
