import type { HeaderFooterImage, Workbook } from 'ooxml-core/xlsx';
/** `data:` URL of the image part, or undefined when the source no longer holds it. */
export declare function headerFooterImageUrl(workbook: Workbook, image: HeaderFooterImage): string | undefined;
/** Produces an image URL from embedded media bytes. */
export declare function workbookImageUrl(workbook: Workbook, image: Pick<HeaderFooterImage, 'partName' | 'contentType'>): string | undefined;
/** CSS pixel size of a header picture at the page scale (96 dpi, so 4/3 pixel per point). */
export declare function headerFooterImageSize(image: HeaderFooterImage, scale: number): {
    width: number;
    height: number;
};
