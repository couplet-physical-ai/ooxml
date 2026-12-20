import type { DrawingPictureEffect } from 'ooxml-core/drawingml';
export interface PicturePixelImage {
    url: string;
    width: number;
    height: number;
}
export declare const needsPicturePixels: (effects: readonly DrawingPictureEffect[]) => boolean;
export declare function cachedPicturePixels(url: string, effects: readonly DrawingPictureEffect[], scheme?: Readonly<Record<string, string>>): PicturePixelImage | undefined;
/** Rasterize nonlinear stages in order, flattening preceding SVG effects before each pixel stage. */
export declare function probePicturePixels(doc: Document, url: string, effects: readonly DrawingPictureEffect[], scheme?: Readonly<Record<string, string>>): Promise<PicturePixelImage | undefined>;
