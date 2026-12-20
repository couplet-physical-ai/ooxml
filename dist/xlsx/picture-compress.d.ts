import type { PictureCompression } from '../form/picture-compression.js';
/** Compress a copy so the workbook keeps its original media available for undo. */
export declare function compressPicture(bytes: Uint8Array, options: PictureCompression): Promise<Blob | undefined>;
