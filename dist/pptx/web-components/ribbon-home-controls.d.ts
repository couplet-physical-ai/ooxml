import type { RibbonHomeControlSpec, RibbonHomeIntent, RibbonHomeViewState } from '../render/index.js';
import type { HomeLayoutArtwork } from './ribbon-home-layout.js';
/** What a control builder needs from the element that hosts it. */
export interface HomeControlContext {
    doc: Document;
    request(intent: RibbonHomeIntent): void;
    popupChange(id: string, open: boolean): void;
    artwork(): HomeLayoutArtwork | undefined;
}
/** A built control: its node, the anchor hosts use, and how it reflects state. */
export interface HomeControl {
    node: HTMLElement;
    anchor: HTMLElement;
    buttons: Array<[string, HTMLElement]>;
    sync(state: RibbonHomeViewState): void;
}
/** A button that opens a popover (menu, colour or layout gallery) the element renders itself. */
export declare function buildPopupControl(ctx: HomeControlContext, control: RibbonHomeControlSpec): HomeControl;
/** A field (family, size) or icon-only menu (spacing, direction, columns) on `pptx-ui-select`. */
export declare function buildSelectControl(ctx: HomeControlContext, control: RibbonHomeControlSpec): HomeControl;
/** A number spinner (the outline width). */
export declare function buildNumberControl(ctx: HomeControlContext, control: RibbonHomeControlSpec): HomeControl;
//# sourceMappingURL=ribbon-home-controls.d.ts.map