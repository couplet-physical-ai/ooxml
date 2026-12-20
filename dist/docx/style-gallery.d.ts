import { type DocumentModel } from 'ooxml-core/docx';
/**
 * One tile: a style id (`''` is the paragraph's own default) and its name. `label`, when set, is
 * the name shown instead (a built-in style's name in the interface language); the gallery's
 * rules still read `name`.
 */
export interface GalleryStyle {
    id: string;
    name: string;
    label?: string;
}
export type StyleKind = 'paragraph' | 'character';
/** The paragraph styles Word shows as gallery tiles: the default first, technical styles left out. */
export declare function recommendedStyles(all: readonly GalleryStyle[]): GalleryStyle[];
/** The character styles Word offers in the gallery (Emphasis, Strong, ...), not linked or technical ones. */
export declare function recommendedCharacterStyles(all: readonly GalleryStyle[]): GalleryStyle[];
/** A tile previewing `style` on paper; `choose` receives the style id when it is clicked. */
/** Word shows built-in style names capitalised ("Heading 1") although the file stores "heading 1". */
export declare const displayStyleName: (name: string) => string;
export declare function createStyleTile(style: GalleryStyle, model: DocumentModel, kind: StyleKind, choose: (id: string) => void): HTMLButtonElement;
/** Marks the tile for `selected` pressed and (un)disables all of them. */
export declare function markSelectedTiles(root: ParentNode, selected: string, disabled: boolean): void;
/** Updates the gallery when its styles or inherited previews change. */
export declare function syncStyleGallery(gallery: HTMLElement, styles: readonly GalleryStyle[], selected: string, model: DocumentModel, choose: (id: string) => void, disabled: boolean): void;
