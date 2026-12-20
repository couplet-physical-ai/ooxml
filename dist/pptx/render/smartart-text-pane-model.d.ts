import type { PptxSmartArtData, PptxSmartArtNodeStyle } from 'ooxml-core/pptx';
type Translate = (key: string, params?: Record<string, string | number>) => string;
/** One outline line, in the shape `office-ui-smartart-text-pane` takes. */
export interface SmartArtTextPaneLine {
    id: string;
    text: string;
    level: number;
    /** The item number of a top-level line, a bullet for a deeper one. */
    marker: string;
    label: string;
    style?: PptxSmartArtNodeStyle;
    inheritedFillColor: string;
    canMoveUp: boolean;
    canMoveDown: boolean;
    canRemove: boolean;
    /** Sub-items are added under top-level lines only. */
    canAddChild: boolean;
}
/** What the pane shows for a diagram. */
export interface SmartArtTextPaneView {
    lines: SmartArtTextPaneLine[];
    /** The layout holds no more top-level shapes. */
    appendDisabled: boolean;
    /** The layout's shape-count hint, the extra connections note and the keyboard hint. */
    notes: string[];
}
/** A request from the pane, as the pptx alias reads it from the element's events. */
export type SmartArtTextPaneRequest = {
    kind: 'text';
    id: string;
    text: string;
} | {
    kind: 'add' | 'remove' | 'promote' | 'demote' | 'addChild';
    id: string;
} | {
    kind: 'move';
    id: string;
    direction: 1 | -1;
} | {
    kind: 'append';
} | {
    kind: 'style';
    id: string;
    style: Partial<PptxSmartArtNodeStyle>;
};
/** The edited data and the line to focus after it lands. */
export interface SmartArtTextPaneEdit {
    data: PptxSmartArtData;
    focusNodeId?: string;
}
/** The outline, notes and append state for `data`. */
export declare function smartArtTextPaneView(data: PptxSmartArtData, t: Translate): SmartArtTextPaneView;
/**
 * The edit a pane request makes, or `undefined` when it changes nothing or the layout refuses it
 * (removing a shape the layout needs, appending past its maximum). `subItemText` labels a new
 * sub-item.
 */
export declare function applySmartArtTextPaneRequest(data: PptxSmartArtData, request: SmartArtTextPaneRequest, subItemText: string): SmartArtTextPaneEdit | undefined;
export {};
//# sourceMappingURL=smartart-text-pane-model.d.ts.map