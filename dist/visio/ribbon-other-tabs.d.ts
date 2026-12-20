export { buildProcessPanel, buildReviewPanel } from './ribbon-review.js';
/** Visio's Insert tab: Pages, Illustrations, Diagram Parts, Add-ins, Links and Text. */
export declare function buildInsertPanel(doc: Document, panel: HTMLElement): void;
/** Visio's Design tab: Page Setup, Themes, Variants, Backgrounds and Layout. */
export declare function buildDesignPanel(doc: Document, panel: HTMLElement): void;
/** Visio's Data tab. Shape Data Window maps to the viewer's shape inspector. */
export declare function buildDataPanel(doc: Document, panel: HTMLElement): void;
/** Visio's Help tab. Help and Show Training open the viewer guide; support is not connected. */
export declare function buildHelpPanel(doc: Document, panel: HTMLElement): void;
