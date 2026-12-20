import { type PictureCompression } from '../form/picture-compression.js';
export interface PictureCompressRequest {
    bytes: Uint8Array<ArrayBuffer>;
    options: PictureCompression;
}
export type PictureCompressResponse = {
    kind: 'compressed';
    image: Blob;
} | {
    kind: 'unchanged';
} | {
    kind: 'error';
};
