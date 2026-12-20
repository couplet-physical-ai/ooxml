export interface PictureCompression {
    width: number;
    height: number;
    ppi: number;
    crop: readonly [left: number, top: number, right: number, bottom: number];
    deleteCrop: boolean;
}
interface OpenPicture {
    bitmap: ImageBitmap;
    source: Blob;
}
export declare function openRaster(source: Blob, header: {
    width: number;
    height: number;
}): Promise<OpenPicture>;
export declare function contextFor(width: number, height: number): OffscreenCanvasRenderingContext2D;
/**
 * The factor, at most 1, that leaves a `pixels`-sized picture with no more than `ppi` pixels per
 * inch of its displayed size (`width` and `height` in CSS px, 96 per inch): the source pixels
 * behind the region the crop leaves visible are what is measured, so a cropped picture keeps
 * more of them. Never upscales.
 */
export declare function pictureResampleScale(pixels: {
    width: number;
    height: number;
}, { width, height, ppi, crop }: Pick<PictureCompression, 'width' | 'height' | 'ppi' | 'crop'>): number;
/** Crop in source pixels and downsample to the target resolution without upscaling. */
export declare function compressRaster({ bitmap, source }: OpenPicture, options: PictureCompression): Promise<{
    kind: 'compressed';
    image: Blob;
    deletedCrop: boolean;
}>;
export {};
