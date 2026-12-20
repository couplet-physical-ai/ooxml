import type { RibbonLaunchers } from './ribbon-launchers.js';
/**
 * Office collapses a ribbon group into one button when the window is too narrow for it:
 * the group keeps its icon and caption, and its commands open in a popup. This controller does
 * the same for any ribbon content row in any binding. It only reads and writes attributes
 * (`data-collapsed`, `data-open`) and one injected face button, so framework-owned markup is
 * never replaced; `ribbon-collapse-css` and `ribbon-group` draw the collapsed look.
 */
export declare const COLLAPSE_FACE = "ribbon-collapse";
/** Control artwork (24px grid) that stands for each Home group when it is collapsed. */
export declare const CONTROL_FACE: Readonly<Record<string, string>>;
/** Shared 20px artwork for the other tabs' groups. */
export declare const PATH_FACE: Readonly<Record<string, string>>;
/** The 20px artwork a collapsed group shows: its own, its family's, or a neutral stack. */
export declare function groupFace(id: string): string;
export declare function faceIcon(doc: Document, id: string): SVGSVGElement;
/** Place a group's popup under its face, kept inside the viewport. */
export declare function placeCollapsedGroup(group: HTMLElement, face: HTMLElement): void;
/** Collapse groups from the right until the row fits. Returns the groups left collapsed. */
export declare function reflowRibbon(content: HTMLElement): string[];
export interface RibbonRowOptions {
    /** Corner dialog-launcher buttons, keyed by group id. */
    launchers?: RibbonLaunchers;
}
/** Keep `content` collapsing as its width, tab and children change. Returns a disposer. */
export declare function attachRibbonOverflow(content: HTMLElement, options?: RibbonRowOptions): () => void;
//# sourceMappingURL=ribbon-overflow.d.ts.map