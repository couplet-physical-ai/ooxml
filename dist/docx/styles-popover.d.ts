import type { DocumentModel } from 'ooxml-core/docx';
import { type GalleryStyle } from './style-gallery.js';
/** Everything the expanded gallery and the Styles pane show and can do. */
export interface StylesData {
    /** Recommended styles, for the gallery and its expanded view. */
    paragraph: GalleryStyle[];
    character: GalleryStyle[];
    /** Every style, for the Styles pane. */
    allParagraph: GalleryStyle[];
    allCharacter: GalleryStyle[];
    selectedParagraph: string;
    selectedCharacter: string;
    model: DocumentModel;
    disabled: boolean;
    canAuthor: boolean;
    canModify: boolean;
    author(modify: boolean): void;
    chooseParagraph(id: string): void;
    chooseCharacter(id: string): void;
    clearFormatting(): void;
    openPane(): void;
}
/**
 * Word's expanded Styles gallery: every paragraph style and every character style as preview
 * tiles, then Clear Formatting and the Styles pane. Choosing a tile applies it and closes.
 */
export declare function openStylesGallery(anchor: HTMLElement, data: StylesData, onClose: () => void): void;
