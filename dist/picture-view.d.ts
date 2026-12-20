import type { DrawingFill } from 'ooxml-core/drawingml';
import { type PicturePaintContext } from './picture-paint.js';
import type { PictureMedia } from './picture-paint.js';
export declare function pictureNeedsSvg(fill: Extract<DrawingFill, {
    kind: 'picture';
}> | undefined): boolean;
export declare function pictureSvg(doc: Document, fill: Extract<DrawingFill, {
    kind: 'picture';
}>, url: string | PictureMedia, width: number, height: number, context?: Partial<PicturePaintContext>): SVGSVGElement;
