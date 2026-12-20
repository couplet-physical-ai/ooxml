import { OfficeElement } from '../base.js';
/** One choice of the editing-mode selector (Word's and Excel's Editing / Viewing). */
export interface OfficeRibbonActionsMode {
    value: string;
    label: string;
}
/** Emitted when the user picks another editing mode. */
export type OfficeRibbonModeEvent = CustomEvent<{
    mode: string;
}>;
/**
 * `<office-ui-ribbon-actions>`: the controls Office places at the right end of the ribbon tab row,
 * in Office's order: the editing-mode selector (pencil icon and a native select), Comments (icon
 * and label) and the accent Share button. Put it in `office-ui-ribbon`'s `actions` slot (or at a
 * product tab row's right end). Controlled: the host owns every value and redraws after an event.
 *
 * Properties: `modes` (the selector's choices; empty hides it), `mode`, `mode-label` (its name),
 * `comments-label`, `comments-title`, `comments-pressed`, `comments-count` (a badge when above 0),
 * `no-comments`, `share-label`, `share-title`, `share-pressed` (a live session) and `no-share`.
 * Events: `office-ribbon-mode` `{ mode }`, `office-ribbon-comments` and `office-ribbon-share` (static
 * `modeEvent`, `commentsEvent` and `shareEvent` let a product subclass keep its own names).
 * Parts: `mode`, `mode-select`, `comments`, `share`. Below 900px the labels hide, as in Office's
 * narrow layout; the buttons keep their accessible names through `aria-label`.
 */
export declare class OfficeUiRibbonActions extends OfficeElement {
    static modeEvent: string;
    static commentsEvent: string;
    static shareEvent: string;
    static styles: import("lit").CSSResult[];
    static properties: {
        modes: {
            attribute: boolean;
        };
        mode: {
            type: StringConstructor;
        };
        modeLabel: {
            attribute: string;
            type: StringConstructor;
        };
        commentsLabel: {
            attribute: string;
            type: StringConstructor;
        };
        commentsTitle: {
            attribute: string;
            type: StringConstructor;
        };
        commentsPressed: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        commentsCount: {
            attribute: string;
            type: NumberConstructor;
        };
        noComments: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        shareLabel: {
            attribute: string;
            type: StringConstructor;
        };
        shareTitle: {
            attribute: string;
            type: StringConstructor;
        };
        sharePressed: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        noShare: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
    };
    modes: OfficeRibbonActionsMode[];
    mode: string;
    modeLabel: string;
    commentsLabel: string;
    commentsTitle: string | null;
    commentsPressed: boolean;
    commentsCount: number;
    noComments: boolean;
    shareLabel: string;
    shareTitle: string | null;
    sharePressed: boolean;
    noShare: boolean;
    constructor();
    /** The rendered control of a part, or null before the first render. */
    control(part: 'mode-select' | 'comments' | 'share'): HTMLElement | null;
    private onMode;
    private events;
    protected updated(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineRibbonActions: import("../index.js").Definer;
