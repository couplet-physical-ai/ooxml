import { OfficeElement } from '../base.js';
/**
 * Dropdown command with a menu of `office-ui-menu-item` children (Office's Find, Layers,
 * Align). With a `command` attribute it is a split button: the main part emits that command
 * and the caret opens the menu. Attributes: `label`, `icon`, `command`, `variant="stacked"`, `icon-only`,
 * `disabled`, `main-disabled` (split command only), `title`, `keyshortcuts`. The menu uses the top layer (`popover`) so ribbon
 * overflow never clips it. Keyboard: Enter, Space or ArrowDown open; arrows, Home and End move;
 * Escape and Tab close; focus returns to the trigger. Choosing an item closes the menu; its
 * `office-command` bubbles to the host. A child marked `data-menu-item` (a colour grid, say) takes
 * part in that focus order through its own `focus()`. Just before the menu shows it emits
 * `office-menu-open`, so a host can build the items of a menu nobody has opened yet.
 */
export declare class OfficeUiMenuButton extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        label: {
            type: StringConstructor;
        };
        icon: {
            type: StringConstructor;
        };
        command: {
            type: StringConstructor;
            reflect: boolean;
        };
        keyshortcuts: {
            type: StringConstructor;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        mainDisabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        submenu: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        iconOnly: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        open: {
            state: boolean;
        };
    };
    label: string;
    icon: string | null;
    command: string | null;
    keyshortcuts: string | null;
    disabled: boolean;
    mainDisabled: boolean;
    submenu: boolean;
    iconOnly: boolean;
    open: boolean;
    private outside;
    /** `title` is a native attribute, so it is watched rather than declared as a property. */
    static get observedAttributes(): string[];
    constructor();
    attributeChangedCallback(name: string, old: string | null, value: string | null): void;
    disconnectedCallback(): void;
    private get panel();
    private get split();
    private get nativePopover();
    private items;
    focus(options?: FocusOptions): void;
    private toggle;
    private show;
    /** Keep the open menu inside the viewport: flip left of the trigger's right edge if needed. */
    private place;
    private hide;
    private closed;
    private onMain;
    private onTriggerKey;
    private onMenuKey;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineMenuButton: import("../index.js").Definer;
