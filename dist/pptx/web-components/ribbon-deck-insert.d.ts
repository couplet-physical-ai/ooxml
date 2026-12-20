import type { PhotoAlbumOptions } from 'ooxml-core/pptx';
import type { InsertText } from './ribbon-graphic-insert.js';
export declare function pickReuseSlides(host: HTMLElement, text: InsertText): Promise<{
    source: ArrayBuffer;
    indexes: number[];
} | undefined>;
export declare function pickPhotoAlbum(host: HTMLElement, text: InsertText): Promise<PhotoAlbumOptions | undefined>;
export declare function downloadPhotoAlbum(options: PhotoAlbumOptions): Promise<void>;
//# sourceMappingURL=ribbon-deck-insert.d.ts.map