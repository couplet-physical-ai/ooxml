import type { PptxElement } from 'ooxml-core/pptx';
import type { RibbonControlId } from './customization/ribbon-control-ids.js';
import type { AlignEdge } from './element-align.js';
import type { RibbonHomeItem } from './ribbon-home-spec.js';
export interface DrawingArrangeActions {
    align?: ((edge: AlignEdge) => void) | undefined;
    distribute?: ((axis: 'horizontal' | 'vertical') => void) | undefined;
    flip?: ((axis: 'horizontal' | 'vertical') => void) | undefined;
    rotation?: (() => {
        element: PptxElement | null | undefined;
        patch: (id: string, patch: {
            rotation: number;
        }) => void;
    }) | undefined;
    group?: (() => void) | undefined;
    ungroup?: (() => void) | undefined;
    position?: (() => void) | undefined;
    selectionPane?: (() => void) | undefined;
}
interface ArrangeItem extends RibbonHomeItem {
    action?: keyof DrawingArrangeActions;
    attrs: {
        'data-ribbon-control': RibbonControlId;
    };
}
export declare const HOME_DRAWING_ARRANGE_ITEMS: readonly ArrangeItem[];
export interface DrawingArrangeInput {
    actions: DrawingArrangeActions;
    canEdit: boolean;
    selectedCount: number;
    selectedElement: PptxElement | null | undefined;
    canGroup: boolean;
}
export declare function drawingArrangeItems(input?: DrawingArrangeInput): RibbonHomeItem[];
export declare function runDrawingArrange(value: string, actions: DrawingArrangeActions): boolean;
/** Apply a flip to each selected element of the active slide. */
export declare function flipArrangeSelection(elements: readonly PptxElement[], selectedIds: readonly string[], axis: 'horizontal' | 'vertical', patch: (id: string, change: Partial<Pick<PptxElement, 'flipHorizontal' | 'flipVertical'>>) => void): void;
export declare function quarterTurnPatch(element: PptxElement, clockwise: boolean): {
    rotation: number;
};
export {};
//# sourceMappingURL=ribbon-drawing-arrange.d.ts.map