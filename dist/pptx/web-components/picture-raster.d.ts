export { openRaster, compressRaster } from '../../form/picture-compression.js';
import { type PictureMarks } from './picture-segmentation.js';
import type { PictureWorkerResult } from './picture-worker-protocol.js';
export declare function rasterSegmentationSample(bitmap: ImageBitmap): ImageData;
export declare function removeRasterBackground(bitmap: ImageBitmap, sample: ImageData, marks: PictureMarks, preview: boolean): Promise<Extract<PictureWorkerResult, {
    kind: 'removed';
}>>;
//# sourceMappingURL=picture-raster.d.ts.map