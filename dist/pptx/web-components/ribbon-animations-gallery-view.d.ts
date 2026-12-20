import type { RibbonAnimationsViewState } from '../render/index.js';
export interface AnimationsGalleryItem {
    value: string;
    labelKey: string;
    fallback: string;
}
export interface AnimationsGalleryColumn {
    key: string;
    labelKey: string;
    fallback: string;
    tone: string;
    items: readonly AnimationsGalleryItem[];
}
/**
 * PowerPoint's in-ribbon gallery: one row of icon-over-label tiles that scrolls
 * sideways, closed by a More chevron that drops every effect down as a grid (the
 * ribbon keeps its single-row height). Every effect stays a real button in the accessibility
 * tree (never behind a hover menu); effect families are separated by a rule and
 * named by an accessible group.
 */
export declare function createAnimationsGalleryView(doc: Document, controlId: string, aria: readonly [key: string, fallback: string], columns: readonly AnimationsGalleryColumn[], pick: (columnKey: string, value: string) => void): {
    el: HTMLDivElement;
    sync: (state: RibbonAnimationsViewState) => void;
};
//# sourceMappingURL=ribbon-animations-gallery-view.d.ts.map