import type { PptxElement, PptxImageLikeElement, PptxSlide } from 'ooxml-core/pptx';
export interface PictureRibbonState {
    element: PptxElement | null | undefined;
    /** Every selected element id; Picture Layout converts each selected picture. */
    selectedIds?: readonly string[] | undefined;
    editable: boolean;
    /** File > Options > Advanced, shared with the inspector's chart data grid. */
    followDataPoint?: boolean | undefined;
    translate: (key: string) => string;
    patch: (id: string, patch: Partial<PptxElement>) => void;
    /** Open and focus the description section of the selected object. */
    altText?: ((section: 'picture' | 'altText') => void) | undefined;
    selectionPane?: (() => void) | undefined;
    loadImage?: ((path: string) => Promise<string | undefined>) | undefined;
    /** The active slide scopes multi-object edits even when slides reuse shape IDs. */
    slideIndex?: number | undefined;
    slides?: readonly PptxSlide[] | undefined;
    updateSlides?: ((update: (slides: PptxSlide[]) => PptxSlide[]) => void) | undefined;
}
export type PictureStripGroup = 'picture-adjust' | 'picture-styles' | 'picture-accessibility' | 'picture-arrange';
export declare function canEditPicture(element: PptxImageLikeElement): boolean;
export declare function canProcessPictureRaster(picture: PptxImageLikeElement): boolean;
//# sourceMappingURL=picture-ribbon-state.d.ts.map