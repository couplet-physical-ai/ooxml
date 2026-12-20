/** The 8-byte PNG file signature, always first. */
export declare const PNG_SIGNATURE: Uint8Array<ArrayBuffer>;
/**
 * Frame one PNG chunk: 4-byte big-endian length, 4-byte ASCII type, the raw
 * data, then a CRC-32 over (type + data).
 */
export declare function buildPngChunk(type: string, data: Uint8Array): Uint8Array;
/** PNG colour type for 8-bit-per-channel RGBA (what `getImageData` produces). */
export declare const PNG_COLOR_TYPE_RGBA = 6;
/** Build the `IHDR` chunk for an 8-bit RGBA, non-interlaced image. */
export declare function buildIhdrChunk(width: number, height: number): Uint8Array;
/** Build the empty `IEND` chunk that terminates every PNG file. */
export declare function buildIendChunk(): Uint8Array;
/**
 * Assemble a complete PNG file from its pieces: signature, IHDR, one or more
 * already-framed IDAT chunks (a zlib stream may be split across several
 * IDATs; PNG readers concatenate their data before inflating), and IEND.
 */
export declare function assemblePng(width: number, height: number, idatChunks: readonly Uint8Array[]): Uint8Array;
/** Wrap a raw zlib-compressed byte buffer in one `IDAT` chunk. */
export declare function buildIdatChunk(zlibBytes: Uint8Array): Uint8Array;
//# sourceMappingURL=png-chunk-builder.d.ts.map