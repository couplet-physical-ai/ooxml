/** What a gallery entry looks like: a page thumbnail and a line of detail under the name. */
export interface GalleryLook {
    thumb: SVGSVGElement;
    detail?: string;
}
export type GalleryKind = 'margins' | 'size' | 'orientation' | 'columns' | 'verticalAlign' | 'borders' | 'pageNumber' | 'lineSpacing' | 'pictureStyle' | 'drawingPosition';
/** The thumbnail and detail for `value` of the gallery `kind`; unknown values get a plain page. */
export declare function galleryLook(kind: GalleryKind, value: string, say?: (text: string) => string): GalleryLook;
