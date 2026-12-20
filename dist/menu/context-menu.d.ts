import { type PropertyValues, type TemplateResult } from 'lit';
import { OfficeElement } from '../base.js';
import { type OfficeMenuState } from './menu-model.js';
/**
 * Office's right-click menu, in two modes sharing keyboard, type-ahead and dismissal:
 *
 * - **Children** (self-managed): `office-ui-menu-item` and `office-ui-menu-separator` children.
 *   `openAt(x, y)` shows it in the popover top layer, kept inside the viewport; `close()` hides it.
 *   Choosing an item closes the menu and its `office-command` bubbles to the host.
 * - **Controlled** (moved from pptx-viewer `pptx-ui-context-menu`): set `state`
 *   (`{ x, y, label, items: [{ id, label, separatorBefore?, heading?, danger?, disabled?,
 *   checked?, icon? }], markers?, zIndex?, autoFocus? }`). The host is the fixed box at the
 *   pointer, clamped into the window. It emits `office-menu-request` `{ id }` when a row is chosen
 *   and `office-menu-close` `{ reason: 'escape' | 'outside' | 'tab' }` when dismissed, and never
 *   closes itself: the host removes it or clears its items. While open it takes focus on the first
 *   enabled row and returns focus to the opener when it goes away, unless something else took it.
 *
 * Arrow keys, Home, End and type-ahead (repeating a letter cycles) move between enabled rows.
 * Static `requestEvent`, `closeEvent` and `markerPattern` let a product keep its published names.
 */
export declare class OfficeUiContextMenu extends OfficeElement {
    static requestEvent: string;
    static closeEvent: string;
    static markerPattern: RegExp;
    static styles: import("lit").CSSResult[];
    static properties: {
        label: {
            type: StringConstructor;
        };
        open: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
    };
    label: string | null;
    open: boolean;
    private model;
    private controlled;
    private returnFocus;
    private outside;
    private active;
    private focused;
    private query;
    private queryTimer;
    private markers;
    private listening;
    private opener;
    constructor();
    private get panel();
    private get rows();
    private config;
    connectedCallback(): void;
    disconnectedCallback(): void;
    private typeAhead;
    private isTypeAhead;
    private items;
    /** Show at client coordinates; focus the first enabled item. */
    openAt(x: number, y: number, opener?: HTMLElement | null): void;
    close(): void;
    private closed;
    private onChildKey;
    get state(): OfficeMenuState;
    set state(value: OfficeMenuState);
    private deepActive;
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(changed: PropertyValues<this>): void;
    /** Position the open menu, listen for dismissal and keep focus on the active row. */
    private settle;
    private applyMarkers;
    private place;
    private focusRow;
    private onRowKey;
    private onRowOver;
    private dismiss;
    private readonly onDocumentKey;
    private readonly onDocumentPointer;
    private listen;
    private stopListening;
    private row;
    /** Rows with their rules and headings; a heading opens a labelled group for the rows after it. */
    private rowTemplates;
    protected render(): TemplateResult<1>;
}
export declare const defineContextMenu: import("../index.js").Definer;
