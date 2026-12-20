import { drawingArrangeItems } from './ribbon-drawing-arrange.js';
import type { RibbonHomeLayoutModel, RibbonHomeViewState } from './ribbon-home-spec.js';
import type { HomeColourInput } from './ribbon-home-state.js';
export interface SlidesHomeInput {
    editable: boolean;
    /** The deck offers at least one layout to choose from. */
    hasLayouts: boolean;
    hasSlides: boolean;
    /** False hides Slide Templates for hosts that cannot insert a template. */
    showTemplates: boolean;
    /** New Slide inserts the first layout, so some hosts disable it without layouts. */
    newSlideNeedsLayout: boolean;
    /** Reset and Section need an existing slide in hosts that cannot add one to an empty deck. */
    resetNeedsSlide: boolean;
    /** Layout gallery content: the New Slide caret shows it without a current tile. */
    layouts?: RibbonHomeLayoutModel;
}
/** Slides group gating; the host still opens the layout popovers and runs every edit. */
export declare function slidesHomeControls(input: SlidesHomeInput): RibbonHomeViewState['controls'];
export interface DrawingHomeInput {
    editable: boolean;
    hasSelection: boolean;
    arrange?: Parameters<typeof drawingArrangeItems>[0] | undefined;
    /** Shape type of the Shapes menu's current choice, marked in the list. */
    shapeType?: string;
    /** Shape Fill and Shape Outline popovers; omit to offer no colour data. */
    fill?: HomeColourInput;
    outline?: HomeColourInput;
}
/** Shapes inserts, so it needs only edit rights; the other triggers act on the selection. */
export declare function drawingHomeControls(input: DrawingHomeInput): RibbonHomeViewState['controls'];
export interface ArrangeHomeInput {
    editable: boolean;
    hasSelection: boolean;
    /** The selection holds enough elements to distribute (host-specific threshold). */
    canDistribute: boolean;
}
/** Arrange, flip, order, duplicate and delete act on a selection the user may edit. */
export declare function arrangeHomeControls(input: ArrangeHomeInput): RibbonHomeViewState['controls'];
/** Decode an Align strip intent: an alignment edge, or a distribute axis. */
export declare function arrangeAlignAction(part: string | undefined): {
    kind: 'align';
    edge: 'left' | 'centerH' | 'right' | 'top' | 'middle' | 'bottom';
} | {
    kind: 'distribute';
    axis: 'horizontal' | 'vertical';
} | undefined;
//# sourceMappingURL=ribbon-home-state-objects.d.ts.map