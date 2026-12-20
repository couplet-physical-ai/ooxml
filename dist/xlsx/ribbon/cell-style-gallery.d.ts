import type { Command, RibbonControl } from 'ooxml-core/xlsx/ui';
import type { RenderScope } from './controls.js';
type GalleryControl = Extract<RibbonControl, {
    kind: 'gallery';
}>;
/** Excel's two-row Cell Styles strip, using the same gallery and picker as other products. */
export declare function renderCellStyleGallery(scope: RenderScope, control: GalleryControl, command: Command): HTMLElement;
/** Fold to the labelled Cell Styles button when the ribbon has no room for previews. */
export declare function wireCellStyleGalleries(root: HTMLElement): () => void;
export {};
