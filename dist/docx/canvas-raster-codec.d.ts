import type { compressPictureBytes } from 'ooxml-core/opc/compress-pictures';
export type PictureCodec = NonNullable<Parameters<typeof compressPictureBytes>[2]['codec']>;
/** A codec over `createImageBitmap` and a 2D canvas, or undefined when this browser has none. */
export declare function canvasRasterCodec(): PictureCodec | undefined;
