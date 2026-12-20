import { type TemplateResult } from 'lit';
import { OfficeElement } from '../base.js';
export type OfficeStatusActivateEvent = CustomEvent<{
    id: string;
}>;
/** A text segment at the start of the bar (page count, words, language, save state). */
export interface OfficeStatusText {
    id: string;
    text: string;
    title?: string | undefined;
    /** A labelled text button that emits an activation with this item's id. */
    action?: boolean | undefined;
    tone?: 'idle' | 'saving' | 'error' | undefined;
    /** Announce changes politely (a page counter). */
    live?: boolean | undefined;
    /** Hide on phone widths. */
    narrowHide?: boolean | undefined;
    /** Visually hidden, still read by assistive technology (a live announcement). */
    srOnly?: boolean | undefined;
}
/** A status-bar button (Notes, Comments, a view switch). `label` is its name and ScreenTip. */
export interface OfficeStatusButton {
    id: string;
    icon: string;
    label: string;
    /** Visible text after the glyph; hidden on phone widths. */
    text?: string | undefined;
    pressed?: boolean | undefined;
    hidden?: boolean | undefined;
    /** Offered but unavailable (a view the product does not provide yet). */
    disabled?: boolean | undefined;
}
/** Everything the controlled bar shows, already translated. Absent parts are not rendered. */
export interface OfficeStatusBarState {
    items?: readonly OfficeStatusText[] | undefined;
    toggles?: readonly OfficeStatusButton[] | undefined;
    /** The view switches (Normal, Sorter, Reading); hidden while empty, all hidden or `false`. */
    views?: readonly OfficeStatusButton[] | false | undefined;
    /** Zoom out, percentage (zoom to fit) and zoom in; emits `zoomOut`, `zoomFit`, `zoomIn`. */
    zoom?: {
        percent: number;
        outLabel: string;
        fitLabel: string;
        inLabel: string;
        /** Keeps the named buttons but hides the cluster. */
        hidden?: boolean | undefined;
        /** Glyphs; default `minus` and `plus`. */
        outIcon?: string | undefined;
        inIcon?: string | undefined;
    } | undefined;
}
/**
 * The name of the zoom percentage button that fits the page: the percentage it shows, then what it
 * does (`100%, Zoom to fit`), so the name contains the visible label (WCAG 2.5.3).
 */
export declare const zoomFitName: (percent: number, fitLabel: string) => string;
/**
 * Status bar: `role="group"` named by its `label` attribute (default "Status"). Two ways to fill
 * it. Composed: children, with `slot="end"` pushed to the trailing edge (zoom, view switches).
 * Controlled: set `state` (`OfficeStatusBarState`: start texts, toggles, view switches and a zoom
 * cluster, all translated); every button emits `office-status-activate` `{ id }` (static
 * `activateEvent` lets a product subclass keep its published name). Slots stay available in
 * controlled mode: the default after the texts, `summary` at the start of the trailing group
 * before the toggles and views (Excel's selection statistics), `collaboration` and `end` before
 * the zoom. Keyed
 * children are patched in place, so a focused button survives updates.
 */
export declare class OfficeUiStatusBar extends OfficeElement {
    static activateEvent: string;
    static styles: import("lit").CSSResult[];
    static properties: {
        label: {
            type: StringConstructor;
        };
        hasCollaboration: {
            state: boolean;
        };
    };
    label: string | null;
    hasCollaboration: boolean;
    private model;
    constructor();
    get state(): OfficeStatusBarState | undefined;
    set state(value: OfficeStatusBarState | null | undefined);
    private activate;
    /** Keep native activation out of the host document's navigation shortcuts. */
    private onKeydown;
    protected willUpdate(): void;
    private button;
    private zoomStep;
    protected render(): TemplateResult<1>;
}
export declare const defineStatusBar: import("../index.js").Definer;
