/** One row-band: `bandHeight` full-width RGBA rows, top-to-bottom within the band. */
export interface PngRowBand {
    /** Raw RGBA pixel bytes, `width * 4 * bandHeight` bytes, row-major. */
    readonly pixels: Uint8Array;
    /** Number of rows this band covers. */
    readonly bandHeight: number;
}
/**
 * Encode a full-resolution PNG from a sequence of row-bands, without ever
 * holding the full uncompressed image in memory.
 *
 * @param width     - Full image width in pixels.
 * @param height    - Full image height in pixels. Must equal the sum of every
 *                    band's `bandHeight`.
 * @param rowBands  - Row-bands in top-to-bottom order, each covering the
 *                    full image width.
 */
export declare function encodePngFromRowBands(width: number, height: number, rowBands: AsyncIterable<PngRowBand>): Promise<Uint8Array>;
/**
 * Convenience wrapper for the common non-tiled case: encode a single RGBA
 * pixel buffer already resident in memory (e.g. one `getImageData()` call)
 * as a PNG, via the same row-band streaming path.
 */
export declare function encodePngFromPixels(width: number, height: number, pixels: Uint8Array): Promise<Uint8Array>;
//# sourceMappingURL=streaming-png-encoder.d.ts.map