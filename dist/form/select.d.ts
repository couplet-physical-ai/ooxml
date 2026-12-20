import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
import { type SelectChoice } from './select-menu.js';
/** A programmatic choice; `<option>` elements satisfy the same shape. */
export interface OfficeSelectOption {
    value: string;
    label: string;
    disabled?: boolean;
}
/**
 * Single-select combobox. Moved from pptx-viewer `pptx-ui-select` (the declarative, most complete
 * implementation). Choices come from `<option>` / `<optgroup>` children (with `data-display-label`,
 * `data-description` and font previews through `style="font-family"`), or from the `options`
 * property when there are none. `value`, `disabled`, `selectedIndex`, `aria-label`;
 * `variant="ribbon-font"` (compact ribbon combo that accepts unlisted values, such as a typed font
 * size) or `"ribbon-icon"`; `data-font-picker="family|size"`; an `icon` slot and a `custom` slot at
 * the top of the popup. Keyboard: arrows, Home, End, PageUp/PageDown (8 options), typeahead,
 * Enter/Space, Escape, Tab; disabled and hidden choices are skipped. The popup is a top-layer
 * `popover`, flipped above the trigger when there is more room. `input` then `change` bubble on a
 * user choice; setting a property is silent. Form-associated.
 * The presence of `commit-on-reselect` opts into one bubbling input/change pair when the user
 * chooses the current value (pointer or keyboard). Programmatic value writes stay silent,
 * and disabled controls cannot commit. Omitted: change-only select.
 */
export declare class OfficeUiSelect extends OfficeElement {
    static formAssociated: boolean;
    static shadowRootOptions: {
        clonable?: boolean;
        customElementRegistry?: CustomElementRegistry | null;
        mode: ShadowRootMode;
        serializable?: boolean;
        slotAssignment?: SlotAssignmentMode;
        delegatesFocus: boolean;
    };
    static styles: import("lit").CSSResult[];
    static properties: {
        value: {
            type: StringConstructor;
            reflect: boolean;
            noAccessor: boolean;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        open: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        active: {
            state: boolean;
        };
        choices: {
            state: boolean;
        };
        opened: {
            state: boolean;
        };
    };
    disabled: boolean;
    open: boolean;
    active: number;
    choices: SelectChoice[];
    opened: boolean;
    /** Attributes the trigger renders from: a change repaints it (a relabel on a language switch). */
    static watched: string[];
    private readonly internals;
    private readonly observer;
    private readonly menuId;
    private requested;
    private data;
    private refreshFrame;
    private search;
    private searchTimer;
    private defaultValue;
    constructor();
    /** The `<option>` children, or the programmatic options when there are none. */
    get options(): OfficeSelectOption[];
    set options(next: OfficeSelectOption[]);
    get value(): string;
    set value(next: string);
    get selectedIndex(): number;
    set selectedIndex(index: number);
    private get menu();
    private get trigger();
    focus(options?: FocusOptions): void;
    formResetCallback(): void;
    formDisabledCallback(disabled: boolean): void;
    connectedCallback(): void;
    disconnectedCallback(): void;
    private collect;
    /** Re-read the choices after the `<option>` children or the `options` data changed. */
    private refresh;
    private isUsable;
    private show;
    private close;
    /** The popup is a top-layer popover: show or hide it as `open` changes. */
    private openPopup;
    private closePopup;
    private readonly onOutside;
    /**
     * A scroll that carries the trigger out of its scroll container's visible area closes the
     * list, as a native select does, rather than leaving it floating over the ribbon; any other
     * scroll re-places it. Scrolling inside the list itself changes nothing.
     */
    private readonly onScroll;
    private readonly position;
    private move;
    private commit;
    private onKeyDown;
    private typeAhead;
    protected willUpdate(): void;
    protected updated(changed: PropertyValues<this>): void;
    private optionTemplates;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineSelect: import("../index.js").Definer;
