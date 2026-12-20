import type { PptxLayoutPreview } from 'ooxml-core/pptx';
import type { LayoutPreviewGeometry, RibbonHomeLayoutModel, RibbonHomeViewState } from '../render/index.js';
/**
 * Draws a layout's real artwork inside a tile's scaled surface. The artwork is
 * element rendering that each binding owns; return a disposer to release it.
 */
export type HomeLayoutArtwork = (preview: PptxLayoutPreview, geometry: LayoutPreviewGeometry, container: HTMLElement) => (() => void) | void;
/** Paint the layout gallery; returns a disposer for the artwork drawn by the host. */
export declare function paintHomeLayouts(doc: Document, popup: HTMLElement, model: RibbonHomeLayoutModel | undefined, state: RibbonHomeViewState, artwork: HomeLayoutArtwork | undefined, pick: (path: string) => void): () => void;
/**
 * New Slide's gallery ends with "Slide Templates...": PowerPoint has no such Home button, so the
 * starter-slide dialog lives with the other ways to add a slide. It raises the same request the
 * old button did, and follows that control's disabled and hidden state.
 */
export declare function paintSlideTemplatesEntry(doc: Document, popup: HTMLElement, state: RibbonHomeViewState, open: () => void): void;
//# sourceMappingURL=ribbon-home-layout.d.ts.map