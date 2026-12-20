import { type TemplateResult } from 'lit';
/** A node's own look, as the per-line style tools show and edit it. */
export interface OfficeSmartArtNodeStyle {
    fillColor?: string;
    fontColor?: string;
    bold?: boolean;
    italic?: boolean;
}
/** `office-smartart-node-move` detail: the node and the direction among its siblings. */
export interface OfficeSmartArtNodeMove {
    id: string;
    direction: -1 | 1;
}
/** `office-smartart-node-style` detail: the node and the part of its style that changed. */
export interface OfficeSmartArtNodeStyleChange {
    id: string;
    style: OfficeSmartArtNodeStyle;
}
/** The strings of the line tools (shown only when the pane's `tools` is set). */
export interface OfficeSmartArtTextPaneToolLabels {
    /** The header button that appends a top-level node. */
    add: string;
    moveUp: string;
    moveDown: string;
    addChild: string;
    remove: string;
    /** Tooltip of the remove button when the node cannot be removed. */
    removeUnavailable: string;
    fill: string;
    fontColor: string;
    bold: string;
    italic: string;
}
/** What the tools need of a line; the flags default to allowed. */
export interface OfficeSmartArtToolNode {
    id: string;
    text: string;
    label?: string;
    style?: OfficeSmartArtNodeStyle;
    inheritedFillColor?: string;
    canMoveUp?: boolean;
    canMoveDown?: boolean;
    canRemove?: boolean;
    canAddChild?: boolean;
}
type Fire = (name: string, detail: unknown) => void;
/** The buttons after a line's text: move up, move down, add a sub-item and remove. */
export declare function renderLineActions(node: OfficeSmartArtToolNode, name: string, text: OfficeSmartArtTextPaneToolLabels, disabled: boolean, fire: Fire): TemplateResult;
/** The style row under a line: fill and text colour swatches, bold and italic toggles. */
export declare function renderLineStyle(node: OfficeSmartArtToolNode, name: string, text: OfficeSmartArtTextPaneToolLabels, disabled: boolean, fire: Fire): TemplateResult;
export {};
