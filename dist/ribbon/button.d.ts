import { OfficeElement } from '../base.js';
export type OfficeCommandEvent = CustomEvent<{
    command: string;
}>;
/**
 * Command button. Attributes: `label`, `icon`, `command`, `disabled`, `pressed` (aria-pressed),
 * `expanded` (aria-expanded), `icon-only`, `variant="stacked"`, `size="large|small"` (ribbon
 * large and small commands), `tall` (with `icon-only`: a tool tile), `active`, `badge`, `caret`
 * (a trailing menu chevron), `title`, `keyshortcuts` (forwarded as aria-keyshortcuts).
 * Activation (pointer, Enter, Space) emits one bubbling, composed `office-command` `{ command }`;
 * Enter and Space never reach the host's own key handlers. Nothing happens when disabled.
 * Static `requestEvent`, `idAttribute` and `detailKey`, and the `iconName()` and `showsCaret()`
 * methods, let a product subclass keep its published contract and glyph set.
 */
export declare class OfficeUiButton extends OfficeElement {
    static requestEvent: string;
    static idAttribute: string;
    static detailKey: string;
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
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        pressed: {
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean | undefined;
                toAttribute: (value: unknown) => string | null;
            };
        };
    };
    /** Everything else is an attribute, as it always was (see `OfficeElement.watched`). */
    static watched: string[];
    disabled: boolean;
    pressed: boolean | undefined;
    constructor();
    /** The registered icon to draw; a product subclass may map names onto its glyph set. */
    protected iconName(): string | null;
    /** The tooltip: `title`, else the label of an icon-only button; a product may always show it. */
    protected tooltip(label: string, iconOnly: boolean): string;
    /** Whether the trailing menu chevron shows. */
    protected showsCaret(): boolean;
    private onKeydown;
    private onClick;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineButton: import("../index.js").Definer;
