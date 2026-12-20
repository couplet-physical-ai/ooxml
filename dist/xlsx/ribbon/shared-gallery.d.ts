import type { Command, RibbonControl } from 'ooxml-core/xlsx/ui';
import { type OfficeGallerySection } from '../../ribbon/gallery.js';
import { type RenderScope } from './controls.js';
/** Adapt the immutable shared state to the older mutable Excel ribbon contract. */
export declare function gallerySections(sections: readonly OfficeGallerySection[]): {
    columns: number;
    tileWidth: number;
    tileHeight: number;
    title?: string;
    items: {
        id: string;
        label: string;
        preview?: string;
        applied?: boolean;
    }[];
}[];
/** Thin command adapter over the shared gallery used by PowerPoint. */
export declare function renderSharedGallery(scope: RenderScope, control: Extract<RibbonControl, {
    kind: 'gallery';
}>, command: Command): HTMLElement;
