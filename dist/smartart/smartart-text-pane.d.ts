import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
import { type OfficeSmartArtNodeStyle, type OfficeSmartArtTextPaneToolLabels } from './smartart-text-pane-tools.js';
export type { OfficeSmartArtNodeMove, OfficeSmartArtNodeStyle, OfficeSmartArtNodeStyleChange, OfficeSmartArtTextPaneToolLabels, } from './smartart-text-pane-tools.js';
/** One line of the outline: a node's text at its depth (0 for a top-level node). */
export interface OfficeSmartArtTextNode {
    id: string;
    text: string;
    level: number;
    /** Shown instead of the round bullet, e.g. the item number ("1") of a top-level line. */
    marker?: string;
    /** Accessible name of the line (default: its text, or the placeholder). */
    label?: string;
    /** The node's own look, shown and edited by the style tools. */
    style?: OfficeSmartArtNodeStyle;
    /** Display fill inherited from the diagram when the node has no direct override. */
    inheritedFillColor?: string;
    /** Tool availability; each defaults to allowed. `canRemove` also gates Backspace and Delete. */
    canMoveUp?: boolean;
    canMoveDown?: boolean;
    canRemove?: boolean;
    /** False hides the add sub-item tool for this line. */
    canAddChild?: boolean;
}
/** `office-smartart-text-change` detail. */
export interface OfficeSmartArtTextChange {
    id: string;
    text: string;
}
/**
 * Detail of the node events (`office-smartart-node-add`, `-remove`, `-promote`, `-demote`,
 * `-select`): the node the key was pressed on.
 */
export interface OfficeSmartArtNodeRequest {
    id: string;
}
export interface OfficeSmartArtTextPaneLabels extends OfficeSmartArtTextPaneToolLabels {
    title: string;
    /** Shown in an empty line, as Office shows `[Text]`. */
    placeholder: string;
    close: string;
    /** Accessible name of the outline. */
    outline: string;
    /** Shown when the diagram has no nodes. */
    empty: string;
}
/**
 * `<office-ui-smartart-text-pane>`: the SmartArt text pane every product shares. It shows the
 * diagram's nodes as an outline of text lines indented by level and turns keys into requests the
 * host applies to its diagram model (the pane never edits the model itself):
 *
 * - typing fires `office-smartart-text-change` (`{ id, text }`);
 * - Enter fires `office-smartart-node-add` (add a node after this one, same level);
 * - Tab and Shift+Tab fire `office-smartart-node-demote` and `office-smartart-node-promote`;
 * - Backspace or Delete in an empty line fires `office-smartart-node-remove` (unless the line's
 *   `canRemove` is false);
 * - focusing a line fires `office-smartart-node-select`; Up and Down move between lines.
 *
 * The node events carry `{ id }`. The host sets `nodes` again after applying a request and
 * `selected` to the node to focus (the new node after Enter, the previous one after Backspace).
 * `closable` adds a close button that fires `office-smartart-text-pane-close`. Strings come
 * translated through `labels`.
 *
 * `tools` adds PowerPoint's inspector tools: a header button that fires
 * `office-smartart-node-append`, and per line move up and down (`office-smartart-node-move`,
 * `{ id, direction }`), add sub-item (`office-smartart-node-add-child`), remove
 * (`office-smartart-node-remove`) and a style row (fill and text colour, bold, italic) that fires
 * `office-smartart-node-style` (`{ id, style }`). `disabled` makes the pane read-only, `notes`
 * adds hint lines under the outline and `appendDisabled` disables the header button.
 */
export declare class OfficeUiSmartArtTextPane extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        closable: {
            type: BooleanConstructor;
        };
        selected: {
            type: StringConstructor;
        };
        disabled: {
            type: BooleanConstructor;
        };
        tools: {
            type: BooleanConstructor;
        };
        appendDisabled: {
            type: BooleanConstructor;
            attribute: string;
        };
    };
    /** Shows the close button. */
    closable: boolean;
    /** Read-only: lines and tools are disabled and keys request nothing. */
    disabled: boolean;
    /** Shows the append button and the per-line tools. */
    tools: boolean;
    /** Disables the append button (e.g. the layout holds no more shapes). */
    appendDisabled: boolean;
    /** The id of the node whose line has (or gets) the focus. */
    selected: string | null;
    private list;
    private text;
    private hints;
    private focusPending;
    /** Tracked from focus events: reading a shadow root's `activeElement` is not safe everywhere. */
    private focusWithin;
    constructor();
    /** Hint lines shown under the outline. */
    get notes(): readonly string[];
    set notes(value: readonly string[]);
    get nodes(): readonly OfficeSmartArtTextNode[];
    set nodes(value: readonly OfficeSmartArtTextNode[]);
    get labels(): OfficeSmartArtTextPaneLabels;
    set labels(value: Partial<OfficeSmartArtTextPaneLabels>);
    /** Moves the focus to the selected node's line (or the first line). */
    focusSelected(): void;
    private inputs;
    private onKey;
    protected updated(changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineSmartArtTextPane: import("../index.js").Definer;
