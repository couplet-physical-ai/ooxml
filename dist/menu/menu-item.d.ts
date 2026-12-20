import { OfficeElement } from '../base.js';
/**
 * One menu entry: `command`, `label`, `icon`, `disabled`, `checked` (renders a
 * `menuitemcheckbox`), `description`, `title`. Activation emits `office-command` `{ command }`.
 */
export declare class OfficeUiMenuItem extends OfficeElement {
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
        label: {
            type: StringConstructor;
        };
        icon: {
            type: StringConstructor;
        };
        command: {
            type: StringConstructor;
        };
        description: {
            type: StringConstructor;
        };
        checked: {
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
    };
    label: string;
    icon: string | null;
    command: string | null;
    description: string | null;
    checked: string | null;
    disabled: boolean;
    /** `title` is a native attribute, so it is watched rather than declared as a property. */
    static get observedAttributes(): string[];
    constructor();
    attributeChangedCallback(name: string, old: string | null, value: string | null): void;
    /** Focus the menuitem itself, so arrow navigation never depends on delegatesFocus. */
    focus(options?: FocusOptions): void;
    private onClick;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineMenuItem: import("../index.js").Definer;
