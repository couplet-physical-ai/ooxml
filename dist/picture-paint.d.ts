import type { DrawingFill } from 'ooxml-core/drawingml';
export interface PictureMedia {
    url: string;
    width?: number;
    height?: number;
}
export interface PicturePaintContext {
    scheme?: Readonly<Record<string, string>>;
    width: number;
    height: number;
    rotation?: number;
    flipHorizontal?: boolean;
    flipVertical?: boolean;
}
/** Shared SVG picture paint, clipped in source space before tile/mirror placement. */
export declare function picturePaint(doc: Document, defs: SVGDefsElement, fill: Extract<DrawingFill, {
    kind: 'picture';
}>, media: string | PictureMedia, context?: PicturePaintContext): {
    paint: string;
    unapplied: string[];
    approximated?: string[];
};
