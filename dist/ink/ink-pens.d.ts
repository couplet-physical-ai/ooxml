import type { InkPen } from 'ooxml-core/drawingml';
import { OfficeElement } from '../base.js';
import { type InkPensLabels } from './pen-labels.js';
export { DEFAULT_INK_PENS_LABELS, INK_PEN_COLORS, type InkPensLabels } from './pen-labels.js';
export { inkPenThicknessMm } from './pen-menu.js';
/** `office-ink-pen-select`: a pen was picked (or picked again to open its settings). */
export interface InkPenSelectDetail {
    index: number;
}
/** `office-ink-pen-change`: the current pen's colour or thickness (pixels) changed. */
export interface InkPenChangeDetail {
    index: number;
    color?: string;
    width?: number;
}
/**
 * `<office-ui-ink-pens>`: the Draw tab's pen gallery, shared by every product. Each pen is a
 * toggle drawn as a pen in its own colour with a nib as thick as it draws, pressed while it is the
 * pen in use. Picking the pressed pen again opens its settings: thickness choices and colours (a
 * menu kept inside the window), and Delete Pen. Fires `office-ink-pen-select`,
 * `office-ink-pen-change` and `office-ink-pen-remove` (`{ index }`). `disabled` with
 * `disabledReason` turns the strip off and says why.
 */
export declare class OfficeUiInkPens extends OfficeElement {
    #private;
    static styles: import("lit").CSSResult[];
    static properties: {
        pens: {
            attribute: boolean;
        };
        selected: {
            type: NumberConstructor;
        };
        disabled: {
            type: BooleanConstructor;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            reflect: boolean;
        };
        disabledReason: {
            type: StringConstructor;
            attribute: string;
        };
        labels: {
            attribute: boolean;
        };
    };
    pens: readonly InkPen[];
    selected: number;
    disabled: boolean;
    disabledReason: string;
    labels: InkPensLabels;
    constructor();
    disconnectedCallback(): void;
    /** Closes a pen's settings menu. */
    close(): void;
    protected updated(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineInkPens: import("../index.js").Definer;
