/**
 * Resample the rasters a slide preview draws to a target resolution, for thumbnails: the same
 * crop-aware ppi target as Compress Pictures (`pictureResampleScale`), run in the same picture
 * worker, without changing the deck. Every preview shares one worker and one queue, so previews
 * drawn together still decode one picture at a time.
 *
 * @module render/resample-slide-pictures
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types.js';
/**
 * `slide` with each raster it draws (pictures, also in groups, picture fills and the background)
 * resampled to at most `ppi` pixels per inch of its displayed size. A picture already within the
 * target, a tile, an SVG variant, or one the worker cannot open (not a PNG or JPEG, past the raster
 * limits, undecodable) keeps its URL. The new Blob URLs are pushed to `ownedUrls` for the caller
 * to revoke.
 */
export declare function resampleSlidePictures(slide: PptxSlide, canvasSize: CanvasSize, ppi: number, ownedUrls: string[]): Promise<PptxSlide>;
//# sourceMappingURL=resample-slide-pictures.d.ts.map