/**
 * Visio shows Quick Styles, Themes and Variants as a row of tiles in the ribbon, with a More
 * button for the whole gallery. The shared `office-ui-gallery` draws that row (`mode="inline"`);
 * this module decides how many tiles fit, because the ribbon does not fold its groups: a narrow
 * viewer shows fewer tiles, and a phone-sized one shows the labelled drop-down button instead.
 */
/**
 * `[minimum viewer width, tiles shown]`, widest first. The widths are where the Home and Design
 * rows still fit the viewer with that many tiles. Two tiles are no wider than the labelled
 * drop-down button, so they stay down to the phone layout, where the button returns.
 */
export declare const INLINE_GALLERY_STEPS: Readonly<Record<string, readonly (readonly [number, number])[]>>;
/** How many tiles of gallery `id` a viewer `width` pixels wide shows inline (0: a drop-down). */
export declare function inlineGalleryTiles(id: string, width: number): number;
/** Marks a gallery inline at its widest size; `wireInlineGalleries` narrows it to the viewer. */
export declare function inlineGallery(gallery: HTMLElement, id: string): void;
/** Fits every inline gallery under `root` to a viewer `width` pixels wide. */
export declare function fitInlineGalleries(root: ParentNode, width: number): void;
/** Fits the galleries under `scope` (a ribbon panel built since) to the width `root` was fitted to. */
export declare function refitInlineGalleries(root: ParentNode, scope: ParentNode): void;
/** Keeps the inline galleries fitted to the viewer's width. Returns the disposer. */
export declare function wireInlineGalleries(host: HTMLElement, root: ParentNode): () => void;
