import type { OfficeGalleryState } from '../../controls.js';
import type { RibbonGalleryDescriptor } from '../render/index.js';
export type GalleryTranslate = (key: string, params?: Readonly<Record<string, string | number>>) => string;
export type RibbonGalleryPickEvent = CustomEvent<{
    gallery: string;
    itemId: string;
    /**
     * The context menu entry chosen on the tile (Background Styles: `all` or `selected`), or the
     * `#rrggbb` a footer command that asks for a colour brought (More Colors, Eyedropper).
     */
    action?: string;
}>;
/** A previewable gallery's tile is hovered or keyboard-focused (`gallery-preview`). */
export type RibbonGalleryPreviewEvent = CustomEvent<{
    gallery: string;
    itemId: string;
}>;
/** The preview stopped (`gallery-preview-end`): leave, close or pick. */
export type RibbonGalleryPreviewEndEvent = CustomEvent<{
    gallery: string;
}>;
export interface PptxUiRibbonGalleryElement extends HTMLElement {
    /** The dropdown or More button; a panel (`mode="panel"`) has none. */
    readonly trigger: HTMLButtonElement;
    readonly popup: HTMLElement;
    descriptor: RibbonGalleryDescriptor | undefined;
    translateLabel: GalleryTranslate;
    disabled: boolean;
    open: boolean;
    close(): void;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-gallery': PptxUiRibbonGalleryElement;
    }
}
/** A pptx descriptor (catalogue keys, raw command path) resolved into the shared gallery state. */
export declare function officeGalleryState(descriptor: RibbonGalleryDescriptor, t: GalleryTranslate): OfficeGalleryState;
/**
 * `pptx-ui-ribbon-gallery`: the shared `office-ui-gallery` under its published pptx contract.
 * Hosts set `descriptor` (and `translateLabel`); `gallery-pick` `{ gallery, itemId }` and the
 * `data-ribbon-gallery`, `data-ribbon-gallery-popup`, `data-gallery-item` and
 * `data-pptx-compact` hooks stay. The trigger keeps the pptx ribbon artwork.
 */
export declare function definePptxRibbonGallery(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-gallery.d.ts.map