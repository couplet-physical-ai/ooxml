import { OfficeElement } from '../base.js';
/**
 * `<office-ui-format-section label open mixed>`: one collapsible section of a Format pane
 * (Fill, Outline, Size and position, ...). A native disclosure (`<details>`/`<summary>`) in the
 * shadow root, so Enter and Space toggle it and assistive technology announces it as expanded or
 * collapsed; the slotted body stays mounted while closed. `open` is owned by the host: a click
 * on the heading flips it and emits `office-section-toggle` with `{ open }` (cancelable; a
 * cancelled event leaves the section as it was). `mixed` shows a small badge (`mixed-label`,
 * default "Mixed") for a multi-selection whose values differ. `focus()` focuses the heading.
 * Parts: `heading`, `label`, `badge` and `body`.
 */
export declare class OfficeUiFormatSection extends OfficeElement {
    static toggleEvent: string;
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
        };
        mixed: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        mixedLabel: {
            type: StringConstructor;
            attribute: string;
        };
    };
    label: string;
    open: boolean;
    mixed: boolean;
    mixedLabel: string;
    constructor();
    focus(options?: FocusOptions): void;
    private onToggle;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineFormatSection: import("../index.js").Definer;
